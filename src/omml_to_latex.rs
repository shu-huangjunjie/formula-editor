//! Pure-Rust OMML (`<m:oMath>`) -> LaTeX converter (zero Pandoc, sub-millisecond).
use crate::symbol_fonts::decode_text;
use roxmltree::{Document, Node};

const SPACE_DELIMS: &[&str] = &["", "\u{2009}", "\u{205f}", "\u{200a}"];

pub fn wrap_omml_namespaces(fragment: &str) -> String {
    format!(
        r#"<root xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:w16="http://schemas.microsoft.com/office/word/2018/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">{fragment}</root>"#
    )
}

pub fn omml_to_latex(omml_xml: &str) -> Result<String, String> {
    let wrapped = wrap_omml_namespaces(omml_xml);
    let doc = Document::parse(&wrapped).map_err(|e| format!("OMML XML 解析失败：{e}"))?;
    let root = doc
        .root_element()
        .first_element_child()
        .ok_or_else(|| "OMML 片段为空。".to_string())?;
    let mut out = String::new();
    convert_children(root, &mut out);
    Ok(clean_latex(&out))
}

pub fn omml_plain_text(omml_xml: &str) -> String {
    let wrapped = wrap_omml_namespaces(omml_xml);
    let Ok(doc) = Document::parse(&wrapped) else {
        return String::new();
    };
    let mut s = String::new();
    for node in doc.descendants() {
        if node.is_element() && node.tag_name().name() == "r" {
            s.push_str(&semantic_run_text(node));
        }
    }
    s
}

fn find_child<'a, 'input>(node: Node<'a, 'input>, local: &str) -> Option<Node<'a, 'input>> {
    node.children().find(|c| c.is_element() && c.tag_name().name() == local)
}

fn prop_enabled(props: Option<Node>, local: &str) -> bool {
    let Some(p) = props else { return false };
    let Some(item) = find_child(p, local) else { return false };
    let val = item.attributes().find(|a| a.name() == "val").map(|a| a.value()).unwrap_or("1");
    !matches!(val, "0" | "false" | "off")
}

fn attr_val<'a>(node: Node<'a, 'a>, local: &str) -> Option<&'a str> {
    node.attributes().find(|a| a.name() == local).map(|a| a.value())
}

pub fn is_upright_anchor_node(node: Node) -> bool {
    if !node.is_element() || node.tag_name().name() != "phant" {
        return false;
    }
    let Some(props) = find_child(node, "phantPr") else { return false };
    let Some(show) = find_child(props, "show") else { return false };
    if !matches!(attr_val(show, "val"), Some("0" | "false" | "off")) {
        return false;
    }
    if !(prop_enabled(Some(props), "zeroWid")
        && prop_enabled(Some(props), "zeroAsc")
        && prop_enabled(Some(props), "zeroDesc"))
    {
        return false;
    }
    let Some(base) = find_child(node, "e") else { return false };
    base.children().filter(|c| c.is_element()).all(|c| c.tag_name().name() == "argPr")
}

fn is_spacing_delim(node: Node) -> bool {
    if node.tag_name().name() != "d" {
        return false;
    }
    let Some(props) = find_child(node, "dPr") else { return false };
    let Some(grow) = find_child(props, "grow") else { return false };
    if !matches!(attr_val(grow, "val"), Some("0" | "false" | "off")) {
        return false;
    }
    let beg = find_child(props, "begChr").and_then(|n| attr_val(n, "val"));
    let end = find_child(props, "endChr").and_then(|n| attr_val(n, "val"));
    matches!((beg, end), (Some(b), Some(e)) if SPACE_DELIMS.contains(&b) && SPACE_DELIMS.contains(&e))
}

pub fn semantic_run_text(run: Node) -> String {
    let mut raw = String::new();
    for c in run.children() {
        if c.is_element() && c.tag_name().name() == "t" {
            if let Some(t) = c.text() {
                raw.push_str(t);
            }
        }
    }
    if raw.is_empty() {
        return raw;
    }
    let mpr = find_child(run, "rPr");
    let wpr = run.children().find(|c| {
        c.is_element()
            && c.tag_name().name() == "rPr"
            && c.tag_name().namespace() == Some(crate::latex_to_omml::W_NS)
    });
    let apr = run.children().find(|c| {
        c.is_element()
            && c.tag_name().name() == "rPr"
            && c.tag_name().namespace() == Some(crate::latex_to_omml::A_NS)
    });

    let (face, primary) = if let Some(w) = wpr {
        if let Some(rf) = find_child(w, "rFonts") {
            let f = attr_val(rf, "ascii")
                .or_else(|| attr_val(rf, "hAnsi"))
                .or_else(|| attr_val(rf, "eastAsia"))
                .unwrap_or("");
            let cs = attr_val(rf, "cs").unwrap_or("");
            (f, cs)
        } else {
            ("", "")
        }
    } else if let Some(a) = apr {
        let f = find_child(a, "latin").and_then(|l| attr_val(l, "typeface")).unwrap_or("");
        let cs = find_child(a, "cs").and_then(|l| attr_val(l, "typeface")).unwrap_or("");
        (f, cs)
    } else {
        ("", "")
    };

    let m_props = run.children().find(|c| {
        c.is_element()
            && c.tag_name().name() == "rPr"
            && c.tag_name().namespace() == Some(crate::latex_to_omml::M_NS)
    }).or(mpr);

    let owned = primary == crate::symbol_fonts::PRIMARY
        && prop_enabled(m_props, "lit")
        && prop_enabled(m_props, "nor");
    decode_text(&raw, face, owned)
}

fn unicode_char_to_latex(ch: char) -> Option<&'static str> {
    Some(match ch {
        'α' => "\\alpha", 'β' => "\\beta", 'γ' => "\\gamma", 'δ' => "\\delta",
        'ε' | 'ϵ' => "\\epsilon", 'ζ' => "\\zeta", 'η' => "\\eta", 'θ' => "\\theta",
        'ι' => "\\iota", 'κ' => "\\kappa", 'λ' => "\\lambda", 'μ' | 'µ' => "\\mu",
        'ν' => "\\nu", 'ξ' => "\\xi", 'π' => "\\pi", 'ρ' => "\\rho",
        'σ' => "\\sigma", 'τ' => "\\tau", 'υ' => "\\upsilon", 'φ' | 'ϕ' => "\\phi",
        'χ' => "\\chi", 'ψ' => "\\psi", 'ω' => "\\omega",
        'Γ' => "\\Gamma", 'Δ' | '∆' => "\\Delta", 'Θ' => "\\Theta", 'Λ' => "\\Lambda",
        'Ξ' => "\\Xi", 'Π' => "\\Pi", 'Σ' => "\\Sigma", 'Φ' => "\\Phi",
        'Ψ' => "\\Psi", 'Ω' | 'Ω' => "\\Omega",
        '∂' => "\\partial", '∇' => "\\nabla", '∞' => "\\infty", '±' => "\\pm",
        '∓' => "\\mp", '×' => "\\times", '÷' => "\\div", '·' | '⋅' => "\\cdot",
        '≤' => "\\le", '≥' => "\\ge", '≠' => "\\ne", '≈' => "\\approx",
        '≡' => "\\equiv", '∼' => "\\sim", '∝' => "\\propto", '→' => "\\rightarrow",
        '←' => "\\leftarrow", '↔' => "\\leftrightarrow", '⇒' => "\\Rightarrow",
        '⇐' => "\\Leftarrow", '⇔' => "\\Leftrightarrow", '⇌' => "\\rightleftharpoons",
        '↑' => "\\uparrow", '↓' => "\\downarrow", '∈' => "\\in", '∉' => "\\notin",
        '⊂' => "\\subset", '⊆' => "\\subseteq", '∪' => "\\cup", '∩' => "\\cap",
        '∀' => "\\forall", '∃' => "\\exists", '∅' => "\\emptyset", '∑' => "\\sum",
        '∏' => "\\prod", '∫' => "\\int", '∬' => "\\iint", '∭' => "\\iiint",
        '∮' => "\\oint", 'ℏ' => "\\hbar", 'ℓ' => "\\ell", '⋯' => "\\cdots",
        '…' => "\\ldots", '⋮' => "\\vdots", '⋱' => "\\ddots", '−' => "-",
        'ℝ' => "\\mathbb{R}", 'ℕ' => "\\mathbb{N}", 'ℤ' => "\\mathbb{Z}",
        'ℚ' => "\\mathbb{Q}", 'ℂ' => "\\mathbb{C}",
        _ => return None,
    })
}

fn ends_with_latex_cmd(s: &str) -> bool {
    let bytes = s.as_bytes();
    let mut i = bytes.len();
    while i > 0 && bytes[i - 1].is_ascii_alphabetic() {
        i -= 1;
    }
    i < bytes.len() && i > 0 && bytes[i - 1] == b'\\'
}

fn emit_latex_chars(text: &str, out: &mut String) {
    let chars: Vec<char> = text.chars().collect();
    for (idx, &ch) in chars.iter().enumerate() {
        if let Some(cmd) = unicode_char_to_latex(ch) {
            out.push_str(cmd);
            if cmd.starts_with('\\') && !cmd.ends_with('}') {
                if let Some(&next) = chars.get(idx + 1) {
                    if next.is_ascii_alphabetic() {
                        out.push(' ');
                    }
                }
            }
        } else {
            if ch.is_ascii_alphabetic() && ends_with_latex_cmd(out) {
                out.push(' ');
            }
            out.push(ch);
        }
    }
}

fn convert_run(run: Node, out: &mut String) {
    let text = semantic_run_text(run);
    if text.is_empty() {
        return;
    }
    let mpr = run.children().find(|c| {
        c.is_element()
            && c.tag_name().name() == "rPr"
            && c.tag_name().namespace() == Some(crate::latex_to_omml::M_NS)
    });
    let wpr = run.children().find(|c| {
        c.is_element()
            && c.tag_name().name() == "rPr"
            && c.tag_name().namespace() == Some(crate::latex_to_omml::W_NS)
    });

    let is_nor = prop_enabled(mpr, "nor");
    let is_lit = prop_enabled(mpr, "lit");
    let sty = mpr.and_then(|p| find_child(p, "sty")).and_then(|s| attr_val(s, "val"));
    let scr = mpr.and_then(|p| find_child(p, "scr")).and_then(|s| attr_val(s, "val"));

    // Genuine text run (m:nor without m:lit)
    if is_nor && !is_lit {
        out.push_str(&format!("\\text{{{text}}}"));
        return;
    }

    // Check bold/italic on formatter-owned runs (m:nor + m:lit) or native m:sty
    let bold = sty == Some("b")
        || sty == Some("bi")
        || (is_nor && is_lit && prop_enabled(wpr, "b"));
    let italic = sty == Some("i")
        || sty == Some("bi")
        || (is_nor && is_lit && prop_enabled(wpr, "i"));

    if scr == Some("double-struck") {
        out.push_str(&format!("\\mathbb{{{text}}}"));
        return;
    }
    if bold && text.chars().all(|c| c.is_ascii_alphanumeric()) {
        out.push_str(&format!("\\mathbf{{{text}}}"));
        return;
    }
    if is_nor && is_lit && !italic && !bold && text.len() > 1 && text.chars().all(|c| c.is_ascii_alphabetic()) {
        out.push_str(&format!("\\text{{{text}}}"));
        return;
    }
    emit_latex_chars(&text, out);
}

fn convert_children(parent: Node, out: &mut String) {
    for child in parent.children().filter(|c| c.is_element()) {
        convert_node(child, out);
    }
}

fn convert_arg(parent: Node, name: &str) -> String {
    let mut s = String::new();
    if let Some(child) = find_child(parent, name) {
        convert_children(child, &mut s);
    }
    s
}

fn convert_node(node: Node, out: &mut String) {
    let tag = node.tag_name().name();
    if tag.ends_with("Pr") {
        return;
    }
    match tag {
        "oMath" | "oMathPara" | "e" | "box" => {
            if tag == "box" {
                out.push_str(&convert_arg(node, "e"));
            } else {
                convert_children(node, out);
            }
        }
        "phant" => {
            if !is_upright_anchor_node(node) {
                let inner = convert_arg(node, "e");
                out.push_str(&format!("\\phantom{{{inner}}}"));
            }
        }
        "r" => convert_run(node, out),
        "f" => {
            let num = convert_arg(node, "num");
            let den = convert_arg(node, "den");
            out.push_str(&format!("\\frac{{{num}}}{{{den}}}"));
        }
        "rad" => {
            let deg = convert_arg(node, "deg");
            let base = convert_arg(node, "e");
            if deg.trim().is_empty() {
                out.push_str(&format!("\\sqrt{{{base}}}"));
            } else {
                out.push_str(&format!("\\sqrt[{deg}]{{{base}}}"));
            }
        }
        "sSub" => {
            let base = convert_arg(node, "e");
            let sub = convert_arg(node, "sub");
            out.push_str(&format!("{base}_{{{sub}}}"));
        }
        "sSup" => {
            let base = convert_arg(node, "e");
            let sup = convert_arg(node, "sup");
            out.push_str(&format!("{base}^{{{sup}}}"));
        }
        "sSubSup" => {
            let base = convert_arg(node, "e");
            let sub = convert_arg(node, "sub");
            let sup = convert_arg(node, "sup");
            out.push_str(&format!("{base}_{{{sub}}}^{{{sup}}}"));
        }
        "nary" => {
            let props = find_child(node, "naryPr");
            let chr = props
                .and_then(|p| find_child(p, "chr"))
                .and_then(|c| attr_val(c, "val"))
                .unwrap_or("∫");
            let op = chr
                .chars()
                .next()
                .and_then(unicode_char_to_latex)
                .unwrap_or("\\int");
            let sub = convert_arg(node, "sub");
            let sup = convert_arg(node, "sup");
            let base = convert_arg(node, "e");
            out.push_str(op);
            if !sub.is_empty() {
                out.push_str(&format!("_{{{sub}}}"));
            }
            if !sup.is_empty() {
                out.push_str(&format!("^{{{sup}}}"));
            }
            if !base.is_empty() {
                out.push(' ');
                out.push_str(&base);
            }
        }
        "d" => {
            if is_spacing_delim(node) {
                out.push_str(&convert_arg(node, "e"));
                return;
            }
            let props = find_child(node, "dPr");
            let beg = props.and_then(|p| find_child(p, "begChr")).and_then(|c| attr_val(c, "val")).unwrap_or("(");
            let end = props.and_then(|p| find_child(p, "endChr")).and_then(|c| attr_val(c, "val")).unwrap_or(")");
            let sep = props.and_then(|p| find_child(p, "sepChr")).and_then(|c| attr_val(c, "val")).unwrap_or("|");
            let mut elems = Vec::new();
            for e in node.children().filter(|c| c.is_element() && c.tag_name().name() == "e") {
                let mut part = String::new();
                convert_children(e, &mut part);
                elems.push(part);
            }
            let inner = elems.join(sep);
            let lb = match beg {
                "" => ".",
                "{" => "\\{",
                other => other,
            };
            let rb = match end {
                "" => ".",
                "}" => "\\}",
                other => other,
            };
            out.push_str(&format!("\\left{lb} {inner} \\right{rb}"));
        }
        "m" => {
            let mut rows = Vec::new();
            for mr in node.children().filter(|c| c.is_element() && c.tag_name().name() == "mr") {
                let mut cols = Vec::new();
                for cell in mr.children().filter(|c| c.is_element() && c.tag_name().name() == "e") {
                    let mut s = String::new();
                    convert_children(cell, &mut s);
                    cols.push(s.trim().to_string());
                }
                rows.push(cols.join(" & "));
            }
            out.push_str(&format!("\\begin{{matrix}} {} \\end{{matrix}}", rows.join(" \\\\ ")));
        }
        "acc" => {
            let chr = find_child(node, "accPr")
                .and_then(|p| find_child(p, "chr"))
                .and_then(|c| attr_val(c, "val"))
                .unwrap_or("\u{0302}");
            let base = convert_arg(node, "e");
            let cmd = match chr {
                "\u{0302}" | "^" | "ˆ" => "\\hat",
                "\u{0303}" | "~" | "˜" => "\\tilde",
                "\u{0304}" | "¯" => "\\bar",
                "\u{0307}" | "˙" => "\\dot",
                "\u{0308}" | "¨" => "\\ddot",
                "\u{20D7}" | "→" => "\\vec",
                _ => "\\hat",
            };
            out.push_str(&format!("{cmd}{{{base}}}"));
        }
        "bar" => {
            let pos = find_child(node, "barPr")
                .and_then(|p| find_child(p, "pos"))
                .and_then(|c| attr_val(c, "val"))
                .unwrap_or("top");
            let base = convert_arg(node, "e");
            if pos == "bot" {
                out.push_str(&format!("\\underline{{{base}}}"));
            } else {
                out.push_str(&format!("\\overline{{{base}}}"));
            }
        }
        "groupChr" => {
            let props = find_child(node, "groupChrPr");
            let pos = props
                .and_then(|p| find_child(p, "pos"))
                .and_then(|c| attr_val(c, "val"))
                .unwrap_or("bot");
            let chr = props
                .and_then(|p| find_child(p, "chr"))
                .and_then(|c| attr_val(c, "val"))
                .unwrap_or("");
            let base = convert_arg(node, "e");
            if let Some(arrow_ch) = chr.chars().next().filter(|c| {
                matches!(c, '→' | '←' | '↔' | '⇌' | '⇒' | '⇐' | '⇔')
            }) {
                let cmd = unicode_char_to_latex(arrow_ch).unwrap_or("\\rightarrow");
                let label = base
                    .trim_matches(|c: char| c.is_whitespace() || matches!(c, '\u{2002}' | '\u{2009}' | '\u{205f}'))
                    .trim();
                if pos == "top" {
                    out.push_str(&format!("\\underset{{{label}}}{{{cmd}}}"));
                } else {
                    out.push_str(&format!("\\overset{{{label}}}{{{cmd}}}"));
                }
            } else if pos == "top" {
                out.push_str(&format!("\\overbrace{{{base}}}"));
            } else {
                out.push_str(&format!("\\underbrace{{{base}}}"));
            }
        }
        "limLow" => {
            let base = convert_arg(node, "e");
            let lim = convert_arg(node, "lim");
            out.push_str(&format!("\\underset{{{lim}}}{{{base}}}"));
        }
        "limUpp" => {
            let base = convert_arg(node, "e");
            let lim = convert_arg(node, "lim");
            out.push_str(&format!("\\overset{{{lim}}}{{{base}}}"));
        }
        "func" => {
            let fname = convert_arg(node, "fName");
            let base = convert_arg(node, "e");
            out.push_str(&format!("{fname} {base}"));
        }
        "eqArr" => {
            let mut lines = Vec::new();
            for e in node.children().filter(|c| c.is_element() && c.tag_name().name() == "e") {
                let mut s = String::new();
                convert_children(e, &mut s);
                lines.push(s.trim().to_string());
            }
            out.push_str(&format!("\\begin{{aligned}} {} \\end{{aligned}}", lines.join(" \\\\ ")));
        }
        _ => convert_children(node, out),
    }
}

fn clean_latex(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut prev_space = false;
    for ch in s.trim().chars() {
        if ch.is_whitespace() {
            if !prev_space {
                out.push(' ');
                prev_space = true;
            }
        } else {
            out.push(ch);
            prev_space = false;
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::latex_to_omml::latex_to_omml;

    #[test]
    fn test_round_trip_omml_to_latex() {
        let omml = latex_to_omml(r"\frac{\partial \mathbf{u}}{\partial t} + \nabla \cdot \mathbf{u} = 0").unwrap();
        let back = omml_to_latex(&omml).unwrap();
        assert!(back.contains(r"\frac"));
        assert!(back.contains(r"\partial"));
        assert!(back.contains(r"\mathbf{u}"));
        assert!(back.contains(r"\nabla"));
    }
}
