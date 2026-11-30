//! Translate between Unicode mathematics and Windows Symbol / MT Extra / STIX Two Math fonts.
use once_cell::sync::Lazy;
use std::collections::{HashMap, HashSet};
use unicode_general_category::{get_general_category, GeneralCategory};

pub const PRIMARY: &str = "Times New Roman";
pub const SYMBOL: &str = "Symbol";
pub const EXTRA: &str = "MT Extra";
pub const COMPANION: &str = "STIX Two Math";

const ADOBE_SYMBOL_TXT: &str = include_str!("../assets/fonts/Adobe-Symbol.txt");
const MATH_COVERAGE_JSON: &str = include_str!("../assets/fonts/math-coverage.json");

struct Encodings {
    encode: HashMap<&'static str, HashMap<char, (u16, char)>>,
    decode: HashMap<&'static str, HashMap<char, char>>,
}

static ENCODINGS: Lazy<Encodings> = Lazy::new(|| {
    let aliases: HashSet<char> = ['∆', 'Ω', 'µ', '⁄', '⋅'].into_iter().collect();
    let mut sym_map: HashMap<char, u16> = HashMap::new();
    for line in ADOBE_SYMBOL_TXT.lines() {
        let body = line.split('#').next().unwrap_or("").trim();
        if body.is_empty() {
            continue;
        }
        let mut parts = body.split_whitespace();
        let (Some(code_s), Some(slot_s)) = (parts.next(), parts.next()) else {
            continue;
        };
        let (Ok(code), Ok(slot)) = (u32::from_str_radix(code_s, 16), u16::from_str_radix(slot_s, 16)) else {
            continue;
        };
        let Some(ch) = char::from_u32(code) else {
            continue;
        };
        let cat = get_general_category(ch);
        if (code < 128 && !"!%()/+<=>[]{}|".contains(ch))
            || matches!(cat, GeneralCategory::PrivateUse | GeneralCategory::SpaceSeparator)
        {
            continue;
        }
        if ch != 'ƒ' {
            sym_map.insert(ch, slot);
        }
    }
    sym_map.insert('·', 0xD7);

    let extra_map: HashMap<char, u16> = [
        ('◃', 0x3C), ('▹', 0x3E), ('∐', 0x43), ('ƛ', 0x44), ('∩', 0x49), ('…', 0x4B),
        ('⋯', 0x4C), ('⋮', 0x4D), ('⋰', 0x4E), ('⋱', 0x4F), ('∵', 0x51), ('∪', 0x55),
        ('‵', 0x60), ('↦', 0x61), ('↕', 0x62), ('⇕', 0x63), ('≻', 0x66), ('ℏ', 0x68),
        ('ℓ', 0x6C), ('∓', 0x6D), ('∘', 0x6F), ('≺', 0x70), ('︶', 0x7B), ('︸', 0x7D),
    ]
    .into_iter()
    .collect();

    let mut encode = HashMap::new();
    let mut decode = HashMap::new();
    for (face, table) in [(SYMBOL, sym_map), (EXTRA, extra_map)] {
        let mut enc = HashMap::new();
        let mut dec = HashMap::new();
        for (ch, slot) in table {
            let private = char::from_u32(0xF000 + slot as u32).unwrap();
            let unchanged = (ch as u32) == (slot as u32) && slot < 128;
            let stored = if aliases.contains(&ch) || unchanged {
                char::from_u32(slot as u32).unwrap()
            } else {
                private
            };
            enc.insert(ch, (slot, stored));
            dec.insert(stored, ch);
            if unchanged {
                dec.insert(private, ch);
            }
        }
        encode.insert(face, enc);
        decode.insert(face, dec);
    }
    Encodings { encode, decode }
});

static COMPANION_COVERAGE: Lazy<HashSet<u32>> = Lazy::new(|| {
    let mut set = HashSet::new();
    if let Ok(val) = serde_json::from_str::<serde_json::Value>(MATH_COVERAGE_JSON) {
        if let Some(arr) = val.get("companion").and_then(|v| v.as_array()) {
            for item in arr {
                if let Some(cp) = item.as_u64() {
                    set.insert(cp as u32);
                } else if let Some(pair) = item.as_array() {
                    if pair.len() == 2 {
                        if let (Some(a), Some(b)) = (pair[0].as_u64(), pair[1].as_u64()) {
                            for cp in a..=b {
                                set.insert(cp as u32);
                            }
                        }
                    }
                }
            }
        }
    }
    set
});

pub fn is_mapped_symbol(ch: char) -> bool {
    ENCODINGS.encode[SYMBOL].contains_key(&ch) || ENCODINGS.encode[EXTRA].contains_key(&ch)
}

pub fn math_glyph(ch: char) -> (&'static str, char) {
    let faces = if ch == '…' { [EXTRA, SYMBOL] } else { [SYMBOL, EXTRA] };
    for face in faces {
        if let Some(&(_, stored)) = ENCODINGS.encode[face].get(&ch) {
            return (face, stored);
        }
    }
    let cp = ch as u32;
    let is_greek = (0x0370..=0x03FF).contains(&cp);
    let is_sm = get_general_category(ch) == GeneralCategory::MathSymbol;
    if (is_sm || is_greek) && COMPANION_COVERAGE.contains(&cp) {
        return (COMPANION, ch);
    }
    (PRIMARY, ch)
}

pub fn decode_text(text: &str, face: &str, formatter_owned: bool) -> String {
    let Some(table) = ENCODINGS.decode.get(face) else {
        return text.to_string();
    };
    text.chars()
        .map(|c| {
            let cp = c as u32;
            if formatter_owned || (0xF000..=0xF0FF).contains(&cp) {
                table.get(&c).copied().unwrap_or(c)
            } else {
                c
            }
        })
        .collect()
}

pub fn is_math_font(family: &str) -> bool {
    let lower = family.trim().to_ascii_lowercase();
    lower.contains("math") || lower == "neo euler"
}
