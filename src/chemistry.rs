//! Chemical formula (`\ce{...}`) and physical unit (`\pu{...}`) compiler to clean LaTeX.
use once_cell::sync::Lazy;
use regex::Regex;

static RE_SIMPLE_VAR: Lazy<Regex> = Lazy::new(|| {
    Regex::new(r"^[A-Za-z](?:_(?:\{[^{}]+\}|[A-Za-z0-9])|\^(?:\{[^{}]+\}|[A-Za-z0-9]))?$").unwrap()
});

static RE_STATE_NOTE: Lazy<Regex> = Lazy::new(|| {
    Regex::new(r"^(s|l|g|aq|cr|vit|ads|dil|conc|[\u{4e00}-\u{9fff}]+)$").unwrap()
});

static RE_ARROW_SPACE: Lazy<Regex> = Lazy::new(|| {
    Regex::new(r"([^\s])(<=>|<<=>|<==>|<->|->|<-)").unwrap()
});

fn is_ascii_alpha(c: char) -> bool {
    c.is_ascii_alphabetic()
}

fn is_cjk(c: char) -> bool {
    ('\u{4e00}'..='\u{9fff}').contains(&c) || ('\u{3400}'..='\u{4dbf}').contains(&c)
}

fn read_braced(s: &str, start: usize) -> Result<(String, usize), String> {
    let bytes = s.as_bytes();
    if start >= bytes.len() || bytes[start] != b'{' {
        return Err("Missing opening brace '{'.".into());
    }
    let mut depth = 0usize;
    let mut i = start;
    while i < bytes.len() {
        match bytes[i] {
            b'\\' if i + 1 < bytes.len() => i += 2,
            b'{' => {
                depth += 1;
                i += 1;
            }
            b'}' => {
                depth -= 1;
                if depth == 0 {
                    return Ok((s[start + 1..i].to_string(), i + 1));
                }
                i += 1;
            }
            _ => i += 1,
        }
    }
    Err("Unclosed brace '{' in \\ce or \\pu expression.".into())
}

fn read_bracket(s: &str, start: usize) -> Option<(String, usize)> {
    let bytes = s.as_bytes();
    if start >= bytes.len() || bytes[start] != b'[' {
        return None;
    }
    let mut depth = 0usize;
    let mut i = start;
    while i < bytes.len() {
        match bytes[i] {
            b'[' => {
                depth += 1;
                i += 1;
            }
            b']' => {
                depth -= 1;
                if depth == 0 {
                    return Some((s[start + 1..i].to_string(), i + 1));
                }
                i += 1;
            }
            _ => i += 1,
        }
    }
    None
}

fn format_arrow_label(raw: &str) -> String {
    let t = raw.trim();
    if t.is_empty() {
        return String::new();
    }
    if t.starts_with('$') && t.ends_with('$') && t.len() >= 2 {
        return t[1..t.len() - 1].trim().to_string();
    }
    if t.contains('\\') || RE_SIMPLE_VAR.is_match(t) {
        return t.to_string();
    }
    if t.chars().any(is_cjk) {
        return format!("\\text{{{t}}}");
    }
    if t.chars().any(|c| c.is_ascii_uppercase()) && !t.contains(' ') {
        return chem_to_latex(t).unwrap_or_else(|_| format!("\\text{{{t}}}"));
    }
    format!("\\text{{{t}}}")
}

fn format_charge(charge: &str) -> String {
    let c = charge.trim();
    if c == "+" || c == "-" {
        return c.to_string();
    }
    if let Some(num) = c.strip_suffix('+') {
        if !num.is_empty() && num.chars().all(|ch| ch.is_ascii_digit()) {
            return format!("{num}+");
        }
    }
    if let Some(num) = c.strip_suffix('-') {
        if !num.is_empty() && num.chars().all(|ch| ch.is_ascii_digit()) {
            return format!("{num}-");
        }
    }
    c.to_string()
}

fn split_chem_tokens(expr: &str) -> Vec<String> {
    let mut out = Vec::new();
    let chars: Vec<char> = expr.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        while i < chars.len() && chars[i].is_whitespace() {
            i += 1;
        }
        if i >= chars.len() {
            break;
        }
        // Check reaction arrows (with optional [top][bottom] conditions)
        let rest: String = chars[i..].iter().collect();
        let arrow = ["<=>", "<<=>", "<==>", "<->", "->", "<-"]
            .iter()
            .find(|a| rest.starts_with(*a))
            .copied();
        if let Some(arr) = arrow {
            let mut tok = arr.to_string();
            i += arr.chars().count();
            for _ in 0..2 {
                let tail: String = chars[i..].iter().collect();
                if let Some((inner, consumed)) = read_bracket(&tail, 0) {
                    tok.push('[');
                    tok.push_str(&inner);
                    tok.push(']');
                    i += tail[..consumed].chars().count();
                } else {
                    break;
                }
            }
            out.push(tok);
            continue;
        }
        if chars[i] == '+' && (i + 1 >= chars.len() || chars[i + 1].is_whitespace()) {
            out.push("+".into());
            i += 1;
            continue;
        }
        // Read a species token until whitespace or standalone arrow
        let start = i;
        let mut paren_depth = 0usize;
        let mut brace_depth = 0usize;
        while i < chars.len() {
            let ch = chars[i];
            if ch == '{' {
                brace_depth += 1;
            } else if ch == '}' && brace_depth > 0 {
                brace_depth -= 1;
            } else if ch == '(' {
                paren_depth += 1;
            } else if ch == ')' && paren_depth > 0 {
                paren_depth -= 1;
            } else if ch.is_whitespace() && paren_depth == 0 && brace_depth == 0 {
                break;
            } else if paren_depth == 0 && brace_depth == 0 {
                let sub: String = chars[i..].iter().collect();
                if ["<=>", "<<=>", "<==>", "<->", "->", "<-"].iter().any(|a| sub.starts_with(a)) {
                    break;
                }
            }
            i += 1;
        }
        out.push(chars[start..i].iter().collect());
    }
    out
}

fn compile_species(token: &str) -> String {
    if token == "v" || token == "(v)" || token == "↓" {
        return "\\downarrow".into();
    }
    if token == "^" || token == "(^)" || token == "↑" {
        return "\\uparrow".into();
    }
    let chars: Vec<char> = token.chars().collect();
    let n = chars.len();
    let mut i = 0usize;
    let mut out = String::new();

    // Leading stoichiometric coefficient (e.g., 2H2O, 1/2O2, nH2O)
    let mut coeff_end = 0;
    while coeff_end < n && (chars[coeff_end].is_ascii_digit() || chars[coeff_end] == '/') {
        coeff_end += 1;
    }
    if coeff_end > 0 && coeff_end < n && (chars[coeff_end].is_ascii_uppercase() || chars[coeff_end] == '(' || chars[coeff_end] == '[') {
        let coeff: String = chars[..coeff_end].iter().collect();
        out.push_str(&coeff);
        i = coeff_end;
    } else if n >= 2 && matches!(chars[0], 'n' | 'm' | 'x' | 'y') && chars[1].is_ascii_uppercase() {
        out.push(chars[0]);
        i = 1;
    }

    while i < n {
        let ch = chars[i];

        // Leading isotope notation: ^{14}_{6}C or ^14_6C
        if ch == '^' {
            if i + 1 < n && chars[i + 1] == '{' {
                let tail: String = chars[i + 1..].iter().collect();
                if let Ok((inner, consumed)) = read_braced(&tail, 0) {
                    out.push_str(&format!("^{{{}}}", format_charge(&inner)));
                    i += 1 + tail[..consumed].chars().count();
                    continue;
                }
            }
            let j_start = i + 1;
            let mut j = j_start;
            while j < n && (chars[j].is_ascii_alphanumeric() || chars[j] == '+' || chars[j] == '-') {
                j += 1;
            }
            if j > j_start {
                let sup: String = chars[j_start..j].iter().collect();
                out.push_str(&format!("^{{{}}}", format_charge(&sup)));
                i = j;
                continue;
            }
        }

        if ch == '_' {
            if i + 1 < n && chars[i + 1] == '{' {
                let tail: String = chars[i + 1..].iter().collect();
                if let Ok((inner, consumed)) = read_braced(&tail, 0) {
                    out.push_str(&format!("_{{{inner}}}"));
                    i += 1 + tail[..consumed].chars().count();
                    continue;
                }
            }
            let j_start = i + 1;
            let mut j = j_start;
            while j < n && chars[j].is_ascii_alphanumeric() {
                j += 1;
            }
            if j > j_start {
                let sub: String = chars[j_start..j].iter().collect();
                out.push_str(&format!("_{{{sub}}}"));
                i = j;
                continue;
            }
        }

        // Hydrate dot: CuSO4.5H2O or Fe2O3.xH2O
        if ch == '.' || ch == '*' {
            out.push_str("\\cdot ");
            i += 1;
            // Stoichiometric digits or variable right after dot
            let d_start = i;
            while i < n && chars[i].is_ascii_digit() {
                i += 1;
            }
            if i > d_start {
                let num: String = chars[d_start..i].iter().collect();
                out.push_str(&num);
            } else if i + 1 < n && matches!(chars[i], 'n' | 'm' | 'x' | 'y') && chars[i + 1].is_ascii_uppercase() {
                out.push(chars[i]);
                i += 1;
            }
            continue;
        }

        // Inline covalent bonds inside organic formulas: CH2=CH2, HC#CH, CH3-CH3
        if ch == '=' && i > 0 && i + 1 < n {
            out.push_str("\\text{=}");
            i += 1;
            continue;
        }
        if ch == '#' && i > 0 && i + 1 < n {
            out.push_str("\\equiv ");
            i += 1;
            continue;
        }
        if ch == '-' && i > 0 && i + 1 < n && is_ascii_alpha(chars[i + 1]) {
            out.push_str("\\text{-}");
            i += 1;
            continue;
        }

        // Parenthesized group or state annotation like (aq), (s), (稀)
        if ch == '(' {
            let mut depth = 1usize;
            let mut j = i + 1;
            while j < n && depth > 0 {
                if chars[j] == '(' {
                    depth += 1;
                } else if chars[j] == ')' {
                    depth -= 1;
                }
                j += 1;
            }
            if depth == 0 {
                let inner: String = chars[i + 1..j - 1].iter().collect();
                if RE_STATE_NOTE.is_match(inner.trim()) {
                    out.push_str(&format!("(\\text{{{}}})", inner.trim()));
                } else {
                    out.push('(');
                    out.push_str(&compile_species(&inner));
                    out.push(')');
                }
                i = j;
                // Check subscript digits right after ')'
                let sub_start = i;
                while i < n && chars[i].is_ascii_digit() {
                    i += 1;
                }
                if i > sub_start {
                    let sub: String = chars[sub_start..i].iter().collect();
                    out.push_str(&format!("_{{{sub}}}"));
                }
                continue;
            }
        }

        // Trailing ion charge: Fe3+, SO4^2-, OH-, NH4+, Cl-
        if (ch == '+' || ch == '-') && i + 1 == n {
            out.push_str(&format!("^{{{ch}}}"));
            i += 1;
            continue;
        }

        // Chemical element / upright ASCII letters
        if is_ascii_alpha(ch) {
            let start = i;
            i += 1;
            while i < n && chars[i].is_ascii_lowercase() {
                i += 1;
            }
            let elem: String = chars[start..i].iter().collect();
            out.push_str(&format!("\\text{{{elem}}}"));

            // Check following digits: could be subscript OR trailing charge like Fe3+ / SO42-
            let num_start = i;
            while i < n && chars[i].is_ascii_digit() {
                i += 1;
            }
            if i > num_start {
                let digits: String = chars[num_start..i].iter().collect();
                if i < n && (chars[i] == '+' || chars[i] == '-') && i + 1 == n {
                    // e.g., Fe3+ -> \text{Fe}^{3+}
                    out.push_str(&format!("^{{{digits}{}}}", chars[i]));
                    i += 1;
                } else {
                    out.push_str(&format!("_{{{digits}}}"));
                }
            }
            continue;
        }

        // CJK annotations inside species
        if is_cjk(ch) {
            let start = i;
            while i < n && is_cjk(chars[i]) {
                i += 1;
            }
            let cjk: String = chars[start..i].iter().collect();
            out.push_str(&format!("\\text{{{cjk}}}"));
            continue;
        }

        out.push(ch);
        i += 1;
    }

    out
}

/// Compile a single `\ce{...}` inner chemical expression into standard LaTeX.
pub fn chem_to_latex(expr: &str) -> Result<String, String> {
    let trimmed = expr.trim();
    if trimmed.is_empty() {
        return Ok(String::new());
    }
    let normalized = RE_ARROW_SPACE.replace_all(trimmed, "$1 $2");
    let tokens = split_chem_tokens(&normalized);
    let mut parts = Vec::with_capacity(tokens.len());

    for tok in tokens {
        if tok == "+" {
            parts.push("+".to_string());
            continue;
        }
        // Check reaction arrow
        let arrow_info = [
            ("<=>", "\\rightleftharpoons"),
            ("<<=>", "\\rightleftharpoons"),
            ("<==>", "\\rightleftharpoons"),
            ("<->", "\\leftrightarrow"),
            ("->", "\\rightarrow"),
            ("<-", "\\leftarrow"),
        ]
        .iter()
        .find(|(prefix, _)| tok.starts_with(prefix))
        .copied();

        if let Some((prefix, cmd)) = arrow_info {
            let mut rest = &tok[prefix.len()..];
            let mut top = String::new();
            let mut bot = String::new();
            if let Some((t, consumed)) = read_bracket(rest, 0) {
                top = format_arrow_label(&t);
                rest = &rest[consumed..];
                if let Some((b, _)) = read_bracket(rest, 0) {
                    bot = format_arrow_label(&b);
                }
            }
            let rendered = match (top.is_empty(), bot.is_empty()) {
                (true, true) => cmd.to_string(),
                (false, true) => format!("\\overset{{{top}}}{{{cmd}}}"),
                (true, false) => format!("\\underset{{{bot}}}{{{cmd}}}"),
                (false, false) => format!("\\underset{{{bot}}}{{\\overset{{{top}}}{{{cmd}}}}}"),
            };
            parts.push(rendered);
            continue;
        }
        parts.push(compile_species(&tok));
    }

    Ok(parts.join(" "))
}

/// Compile a `\pu{...}` physical unit expression into standard LaTeX.
pub fn unit_to_latex(expr: &str) -> Result<String, String> {
    let trimmed = expr.trim();
    if trimmed.is_empty() {
        return Ok(String::new());
    }
    let mut out = Vec::new();
    for tok in trimmed.split_whitespace() {
        if tok == "*" || tok == "." {
            out.push("\\cdot".into());
            continue;
        }
        if tok.chars().all(|c| c.is_ascii_digit() || c == '.' || c == '-' || c == '+') {
            out.push(tok.to_string());
            continue;
        }
        // Handle unit^exp or unit/unit
        if let Some((num, den)) = tok.split_once('/') {
            let n = format_unit_atom(num);
            let d = format_unit_atom(den);
            out.push(format!("\\frac{{{n}}}{{{d}}}"));
        } else {
            out.push(format_unit_atom(tok));
        }
    }
    Ok(out.join("\\,"))
}

fn format_unit_atom(atom: &str) -> String {
    let mut res = String::new();
    let chars: Vec<char> = atom.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        if chars[i] == '^' {
            let start = i + 1;
            let mut j = start;
            if j < chars.len() && chars[j] == '{' {
                let tail: String = chars[j..].iter().collect();
                if let Ok((inner, consumed)) = read_braced(&tail, 0) {
                    res.push_str(&format!("^{{{inner}}}"));
                    i = j + tail[..consumed].chars().count();
                    continue;
                }
            }
            while j < chars.len() && (chars[j].is_ascii_alphanumeric() || chars[j] == '-') {
                j += 1;
            }
            let exp: String = chars[start..j].iter().collect();
            res.push_str(&format!("^{{{exp}}}"));
            i = j;
        } else if is_ascii_alpha(chars[i]) {
            let start = i;
            while i < chars.len() && is_ascii_alpha(chars[i]) {
                i += 1;
            }
            let letters: String = chars[start..i].iter().collect();
            res.push_str(&format!("\\text{{{letters}}}"));
        } else if chars[i] == '°' || chars[i] == '℃' {
            res.push_str(&format!("\\text{{{}}}", chars[i]));
            i += 1;
        } else {
            res.push(chars[i]);
            i += 1;
        }
    }
    res
}

/// Expand all `\ce{...}` and `\pu{...}` macros inside a LaTeX string.
pub fn expand_chemistry(latex: &str) -> Result<String, String> {
    if !latex.contains("\\ce{") && !latex.contains("\\pu{") {
        return Ok(latex.to_string());
    }
    let mut result = String::with_capacity(latex.len() + 32);
    let mut i = 0usize;
    while i < latex.len() {
        if latex[i..].starts_with("\\ce{") {
            let (inner, end) = read_braced(latex, i + 3)?;
            result.push_str(&chem_to_latex(&inner)?);
            i = end;
        } else if latex[i..].starts_with("\\pu{") {
            let (inner, end) = read_braced(latex, i + 3)?;
            result.push_str(&unit_to_latex(&inner)?);
            i = end;
        } else {
            let ch = latex[i..].chars().next().unwrap();
            result.push(ch);
            i += ch.len_utf8();
        }
    }
    Ok(result)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_common_reactions() {
        let h2o = chem_to_latex("2H2 + O2 -> 2H2O").unwrap();
        assert!(h2o.contains("\\text{H}_{2}"));
        assert!(h2o.contains("\\rightarrow"));
        assert!(h2o.contains("2\\text{H}_{2}\\text{O}"));

        let hydrate = chem_to_latex("CuSO4.5H2O").unwrap();
        assert!(hydrate.contains("\\cdot 5\\text{H}_{2}\\text{O}"));

        let chinese = chem_to_latex("3Cu + 8HNO3(稀) -> 3Cu(NO3)2 + 2NO ^ + 4H2O").unwrap();
        assert!(chinese.contains("(\\text{稀})"));
        assert!(chinese.contains("\\uparrow"));

        let cond = chem_to_latex("A ->[T_1][p_1] B").unwrap();
        assert!(cond.contains("\\overset{T_1}"));
        assert!(cond.contains("\\underset{p_1}"));

        let alkene = chem_to_latex("CH2=CH2").unwrap();
        assert!(alkene.contains("\\text{=}"));
    }

    #[test]
    fn test_expand_passthrough_and_errors() {
        assert_eq!(expand_chemistry(r"\frac{a}{b}").unwrap(), r"\frac{a}{b}");
        assert!(expand_chemistry(r"\ce{H2O").is_err());
    }
}
