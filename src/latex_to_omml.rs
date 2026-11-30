//! Pure-Rust LaTeX -> MathML -> Office Math (OMML `<m:oMath>`) compiler.
use crate::chemistry::expand_chemistry;
use roxmltree::{Document, Node};

pub const M_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";
pub const W_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
pub const A_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

const NARY_OPS: &[char] = &[
    '∑', '∏', '∐', '∫', '∬', '∭', '∮', '∯', '∰', '⋃', '⋂', '⋁', '⋀', '⨁', '⨂',
];

const ACCENT_CHARS: &[char] = &[
    '\u{0302}', '^', 'ˆ', '\u{0303}', '~', '˜', '\u{0304}', '¯', '\u{0307}', '˙',
    '\u{0308}', '¨', '\u{20D7}', '→', '⃗', '\u{030C}', 'ˇ', '\u{0306}', '˘',
];

fn escape_xml(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            _ => out.push(ch),
        }
    }
    out
}

fn preprocess_latex(raw: &str) -> Result<String, String> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Err("公式内容不能为空。".into());
    }
    let mut s = expand_chemistry(trimmed)?;
    // Normalize common MathLive / LaTeX shorthands for latex2mathml 0.2
    s = s
        .replace("\\displaystyle", "")
        .replace("\\textstyle", "")
        .replace("\\limits", "")
        .replace("\\implies", "\\Rightarrow")
        .replace("\\iff", "\\Leftrightarrow")
        .replace("\\boldsymbol", "\\mathbf")
        .replace("\\bm", "\\mathbf")
        .replace("\\leqslant", "\\le")
        .replace("\\geqslant", "\\ge")
        .replace("\\varepsilon", "\\epsilon")
        .replace("\\varphi", "\\phi");
    Ok(s)
}

/// Convert LaTeX (including `\ce{...}` and `\pu{...}`) to MathML XML string.
pub fn latex_to_mathml(latex: &str) -> Result<String, String> {
    let pre = preprocess_latex(latex)?;
    latex2mathml::latex_to_mathml(&pre, latex2mathml::DisplayStyle::Block)
        .map_err(|e| format!("LaTeX 解析失败：{e}"))
}

/// Convert LaTeX (including `\ce{...}` and `\pu{...}`) directly to native Office Math `<m:oMath>`.
pub fn latex_to_omml(latex: &str) -> Result<String, String> {
    let mml = latex_to_mathml(latex)?;
    mathml_to_omml(&mml)
}

/// Convert a MathML XML document into a native OOXML `<m:oMath>` element string.
pub fn mathml_to_omml(mathml: &str) -> Result<String, String> {
    let doc = Document::parse(mathml).map_err(|e| format!("MathML 解析失败：{e}"))?;
    let root = doc.root_element();
    let mut out = String::with_capacity(mathml.len() * 2);
    out.push_str(&format!(r#"<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">"#));
    emit_children(root, &mut out);
    out.push_str("</m:oMath>");
    Ok(out)
}

fn elem_children<'a, 'input>(node: Node<'a, 'input>) -> Vec<Node<'a, 'input>> {
    node.children().filter(|c| c.is_element()).collect()
}

fn node_text(node: Node) -> String {
    let mut s = String::new();
    for d in node.descendants() {
        if d.is_text() {
            if let Some(t) = d.text() {
                s.push_str(t);
            }
        }
    }
    s
}

fn is_open_delim(s: &str) -> bool {
    matches!(s, "(" | "[" | "{" | "⟨" | "⌈" | "⌊" | "‖" | "|")
}

fn is_close_delim(s: &str) -> bool {
    matches!(s, ")" | "]" | "}" | "⟩" | "⌉" | "⌋" | "‖" | "|")
}

fn is_stretchy_fence_mrow<'a, 'b, 'c>(children: &'a [Node<'b, 'c>]) -> Option<(String, String, &'a [Node<'b, 'c>])> {
    if children.len() < 2 {
        return None;
    }
    let first = children.first()?;
    let last = children.last()?;
    if first.tag_name().name() != "mo" || last.tag_name().name() != "mo" {
        return None;
    }
    let f_stretchy = first.attribute("stretchy") == Some("true") || first.attribute("fence") == Some("true");
    let l_stretchy = last.attribute("stretchy") == Some("true") || last.attribute("fence") == Some("true");
    let beg = node_text(*first).trim().to_string();
    let end = node_text(*last).trim().to_string();
    if (f_stretchy || l_stretchy) && (is_open_delim(&beg) || beg.is_empty()) && (is_close_delim(&end) || end.is_empty()) {
        // Only emit stretchy <m:d> when explicitly stretchy or wrapping tall content (frac/table/rad/nary)
        let inner = &children[1..children.len() - 1];
        let has_tall = inner.iter().any(|n| {
            n.descendants().any(|d| {
                d.is_element()
                    && matches!(
                        d.tag_name().name(),
                        "mfrac" | "mtable" | "msqrt" | "mroot" | "munderover" | "munder" | "mover"
                    )
            })
        });
        if has_tall || (beg == "{" && end.is_empty()) {
            return Some((beg, end, inner));
        }
    }
    None
}

fn is_nary_stop_node(node: Node) -> bool {
    if node.tag_name().name() != "mo" {
        return false;
    }
    let t = node_text(node);
    matches!(
        t.trim(),
        "=" | "<" | ">" | "≤" | "≥" | "≠" | "≈" | "≡" | "∝"
            | "→" | "←" | "↔" | "⇌" | "⇒" | "⇐" | "⇔" | "," | ";"
    )
}

fn emit_node_slice(kids: &[Node], out: &mut String) {
    let mut i = 0;
    while i < kids.len() {
        let child = kids[i];
        // Handle n-ary operator (∫, ∑, ∏, ...) by absorbing its following integrand/summand
        // into <m:nary><m:e>...</m:e></m:nary> so Word never displays an empty placeholder box.
        if is_nary_node(child) {
            let mut end = i + 1;
            while end < kids.len() && !is_nary_stop_node(kids[end]) {
                end += 1;
            }
            emit_nary(child, &kids[i + 1..end], out);
            i = end;
            continue;
        }
        emit_node(child, out);
        i += 1;
    }
}

fn emit_children(parent: Node, out: &mut String) {
    let kids = elem_children(parent);
    if let Some((beg, end, inner)) = is_stretchy_fence_mrow(&kids) {
        emit_delim(&beg, &end, inner, out);
        return;
    }
    emit_node_slice(&kids, out);
}

fn emit_delim(beg: &str, end: &str, inner: &[Node], out: &mut String) {
    out.push_str("<m:d><m:dPr>");
    if beg != "(" {
        out.push_str(&format!(r#"<m:begChr m:val="{}"/>"#, escape_xml(beg)));
    }
    out.push_str(r#"<m:sepChr m:val=""/>"#);
    if end != ")" {
        out.push_str(&format!(r#"<m:endChr m:val="{}"/>"#, escape_xml(end)));
    }
    out.push_str("</m:dPr><m:e>");
    for n in inner {
        emit_node(*n, out);
    }
    out.push_str("</m:e></m:d>");
}

fn is_nary_op_text(s: &str) -> Option<char> {
    let t = s.trim();
    let mut chars = t.chars();
    let c = chars.next()?;
    if chars.next().is_none() && NARY_OPS.contains(&c) {
        Some(c)
    } else {
        None
    }
}

fn is_nary_node(node: Node) -> bool {
    match node.tag_name().name() {
        "mo" => is_nary_op_text(&node_text(node)).is_some(),
        "msub" | "msup" | "msubsup" | "munder" | "mover" | "munderover" => {
            let kids = elem_children(node);
            kids.first()
                .map(|b| b.tag_name().name() == "mo" && is_nary_op_text(&node_text(*b)).is_some())
                .unwrap_or(false)
        }
        _ => false,
    }
}

fn emit_nary(node: Node, body: &[Node], out: &mut String) {
    let tag = node.tag_name().name();
    let kids = elem_children(node);
    let (op_char, sub, sup, lim_loc) = match tag {
        "mo" => (is_nary_op_text(&node_text(node)).unwrap_or('∑'), None, None, "undOvr"),
        "msub" | "munder" => (
            is_nary_op_text(&node_text(kids[0])).unwrap_or('∑'),
            kids.get(1).copied(),
            None,
            if tag == "msub" { "subSup" } else { "undOvr" },
        ),
        "msup" | "mover" => (
            is_nary_op_text(&node_text(kids[0])).unwrap_or('∑'),
            None,
            kids.get(1).copied(),
            if tag == "msup" { "subSup" } else { "undOvr" },
        ),
        "msubsup" | "munderover" => (
            is_nary_op_text(&node_text(kids[0])).unwrap_or('∑'),
            kids.get(1).copied(),
            kids.get(2).copied(),
            if tag == "msubsup" { "subSup" } else { "undOvr" },
        ),
        _ => ('∑', None, None, "undOvr"),
    };
    let effective_loc = if matches!(op_char, '∫' | '∬' | '∭' | '∮' | '∯' | '∰') {
        "subSup"
    } else {
        lim_loc
    };
    out.push_str("<m:nary><m:naryPr>");
    out.push_str(&format!(r#"<m:chr m:val="{}"/>"#, escape_xml(&op_char.to_string())));
    out.push_str(&format!(r#"<m:limLoc m:val="{effective_loc}"/>"#));
    if sub.is_none() {
        out.push_str(r#"<m:subHide m:val="1"/>"#);
    }
    if sup.is_none() {
        out.push_str(r#"<m:supHide m:val="1"/>"#);
    }
    out.push_str("</m:naryPr><m:sub>");
    if let Some(s) = sub {
        emit_node(s, out);
    }
    out.push_str("</m:sub><m:sup>");
    if let Some(s) = sup {
        emit_node(s, out);
    }
    out.push_str("</m:sup><m:e>");
    emit_node_slice(body, out);
    out.push_str("</m:e></m:nary>");
}

fn emit_run(text: &str, variant: Option<&str>, is_text_elem: bool, out: &mut String) {
    if text.is_empty() {
        return;
    }
    let normalized = text.replace('-', "−");
    let display = if is_text_elem { text } else { &normalized };

    out.push_str("<m:r>");
    if is_text_elem {
        out.push_str("<m:rPr><m:nor/></m:rPr>");
    } else if let Some(mv) = variant {
        match mv {
            "normal" => out.push_str(r#"<m:rPr><m:sty m:val="p"/></m:rPr>"#),
            "bold" => out.push_str(r#"<m:rPr><m:sty m:val="b"/></m:rPr>"#),
            "bold-italic" => out.push_str(r#"<m:rPr><m:sty m:val="bi"/></m:rPr>"#),
            "italic" => out.push_str(r#"<m:rPr><m:sty m:val="i"/></m:rPr>"#),
            "double-struck" => out.push_str(r#"<m:rPr><m:scr m:val="double-struck"/><m:sty m:val="p"/></m:rPr>"#),
            "script" => out.push_str(r#"<m:rPr><m:scr m:val="script"/></m:rPr>"#),
            "fraktur" => out.push_str(r#"<m:rPr><m:scr m:val="fraktur"/></m:rPr>"#),
            "sans-serif" => out.push_str(r#"<m:rPr><m:scr m:val="sans-serif"/><m:sty m:val="p"/></m:rPr>"#),
            "monospace" => out.push_str(r#"<m:rPr><m:scr m:val="monospace"/><m:sty m:val="p"/></m:rPr>"#),
            _ => {}
        }
    }
    let preserve = display.starts_with(' ') || display.ends_with(' ');
    if preserve {
        out.push_str(&format!(r#"<m:t xml:space="preserve">{}</m:t>"#, escape_xml(display)));
    } else {
        out.push_str(&format!("<m:t>{}</m:t>", escape_xml(display)));
    }
    out.push_str("</m:r>");
}

fn emit_node(node: Node, out: &mut String) {
    let tag = node.tag_name().name();
    match tag {
        "math" | "mrow" | "mstyle" | "mpadded" | "mphantom" => {
            if tag == "mphantom" {
                out.push_str(r#"<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>"#);
                emit_children(node, out);
                out.push_str("</m:e></m:phant>");
            } else {
                emit_children(node, out);
            }
        }
        "mi" => {
            let text = node_text(node);
            let mv = node.attribute("mathvariant").or_else(|| {
                if text.chars().count() > 1 && text.chars().all(|c| c.is_ascii_alphabetic()) {
                    Some("normal")
                } else {
                    None
                }
            });
            emit_run(&text, mv, false, out);
        }
        "mn" => {
            let text = node_text(node);
            emit_run(&text, Some("normal"), false, out);
        }
        "mo" => {
            let text = node_text(node);
            if is_nary_op_text(&text).is_some() {
                emit_nary(node, &[], out);
            } else {
                emit_run(&text, Some("normal"), false, out);
            }
        }
        "mtext" => {
            let text = node_text(node);
            emit_run(&text, None, true, out);
        }
        "mspace" => {
            emit_run("\u{2009}", None, true, out);
        }
        "mfrac" => {
            let kids = elem_children(node);
            if kids.len() >= 2 {
                let linethick = node.attribute("linethickness");
                out.push_str("<m:f><m:fPr>");
                if linethick == Some("0") || linethick == Some("0pt") {
                    out.push_str(r#"<m:type m:val="noBar"/>"#);
                } else {
                    out.push_str(r#"<m:type m:val="bar"/>"#);
                }
                out.push_str("</m:fPr><m:num>");
                emit_node(kids[0], out);
                out.push_str("</m:num><m:den>");
                emit_node(kids[1], out);
                out.push_str("</m:den></m:f>");
            }
        }
        "msqrt" => {
            out.push_str(r#"<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>"#);
            emit_children(node, out);
            out.push_str("</m:e></m:rad>");
        }
        "mroot" => {
            let kids = elem_children(node);
            if kids.len() >= 2 {
                out.push_str("<m:rad><m:radPr/><m:deg>");
                emit_node(kids[1], out);
                out.push_str("</m:deg><m:e>");
                emit_node(kids[0], out);
                out.push_str("</m:e></m:rad>");
            }
        }
        "msub" => {
            if is_nary_node(node) {
                emit_nary(node, &[], out);
                return;
            }
            let kids = elem_children(node);
            if kids.len() >= 2 {
                out.push_str("<m:sSub><m:e>");
                emit_node(kids[0], out);
                out.push_str("</m:e><m:sub>");
                emit_node(kids[1], out);
                out.push_str("</m:sub></m:sSub>");
            }
        }
        "msup" => {
            if is_nary_node(node) {
                emit_nary(node, &[], out);
                return;
            }
            let kids = elem_children(node);
            if kids.len() >= 2 {
                out.push_str("<m:sSup><m:e>");
                emit_node(kids[0], out);
                out.push_str("</m:e><m:sup>");
                emit_node(kids[1], out);
                out.push_str("</m:sup></m:sSup>");
            }
        }
        "msubsup" => {
            if is_nary_node(node) {
                emit_nary(node, &[], out);
                return;
            }
            let kids = elem_children(node);
            if kids.len() >= 3 {
                out.push_str("<m:sSubSup><m:e>");
                emit_node(kids[0], out);
                out.push_str("</m:e><m:sub>");
                emit_node(kids[1], out);
                out.push_str("</m:sub><m:sup>");
                emit_node(kids[2], out);
                out.push_str("</m:sup></m:sSubSup>");
            }
        }
        "munder" => {
            if is_nary_node(node) {
                emit_nary(node, &[], out);
                return;
            }
            let kids = elem_children(node);
            if kids.len() >= 2 {
                let under_txt = node_text(kids[1]).trim().to_string();
                if under_txt == "⏟" || under_txt == "_" || under_txt == "¯" || under_txt == "\u{0332}" {
                    if under_txt == "⏟" {
                        out.push_str(r#"<m:groupChr><m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/><m:vertJc m:val="top"/></m:groupChrPr><m:e>"#);
                        emit_node(kids[0], out);
                        out.push_str("</m:e></m:groupChr>");
                    } else {
                        out.push_str(r#"<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e>"#);
                        emit_node(kids[0], out);
                        out.push_str("</m:e></m:bar>");
                    }
                } else {
                    out.push_str("<m:limLow><m:e>");
                    emit_node(kids[0], out);
                    out.push_str("</m:e><m:lim>");
                    emit_node(kids[1], out);
                    out.push_str("</m:lim></m:limLow>");
                }
            }
        }
        "mover" => {
            if is_nary_node(node) {
                emit_nary(node, &[], out);
                return;
            }
            let kids = elem_children(node);
            if kids.len() >= 2 {
                let over_txt = node_text(kids[1]).trim().to_string();
                if over_txt == "⏞" {
                    out.push_str(r#"<m:groupChr><m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/><m:vertJc m:val="bot"/></m:groupChrPr><m:e>"#);
                    emit_node(kids[0], out);
                    out.push_str("</m:e></m:groupChr>");
                } else if over_txt == "¯" || over_txt == "\u{0305}" {
                    out.push_str(r#"<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>"#);
                    emit_node(kids[0], out);
                    out.push_str("</m:e></m:bar>");
                } else if over_txt.chars().count() == 1 && ACCENT_CHARS.contains(&over_txt.chars().next().unwrap()) {
                    let ch = match over_txt.chars().next().unwrap() {
                        '^' | 'ˆ' => '\u{0302}',
                        '~' | '˜' => '\u{0303}',
                        '˙' => '\u{0307}',
                        '¨' => '\u{0308}',
                        '→' => '\u{20D7}',
                        other => other,
                    };
                    out.push_str(&format!(r#"<m:acc><m:accPr><m:chr m:val="{}"/></m:accPr><m:e>"#, escape_xml(&ch.to_string())));
                    emit_node(kids[0], out);
                    out.push_str("</m:e></m:acc>");
                } else {
                    out.push_str("<m:limUpp><m:e>");
                    emit_node(kids[0], out);
                    out.push_str("</m:e><m:lim>");
                    emit_node(kids[1], out);
                    out.push_str("</m:lim></m:limUpp>");
                }
            }
        }
        "munderover" => {
            if is_nary_node(node) {
                emit_nary(node, &[], out);
                return;
            }
            let kids = elem_children(node);
            if kids.len() >= 3 {
                out.push_str("<m:limUpp><m:e><m:limLow><m:e>");
                emit_node(kids[0], out);
                out.push_str("</m:e><m:lim>");
                emit_node(kids[1], out);
                out.push_str("</m:lim></m:limLow></m:e><m:lim>");
                emit_node(kids[2], out);
                out.push_str("</m:lim></m:limUpp>");
            }
        }
        "mfenced" => {
            let open = node.attribute("open").unwrap_or("(");
            let close = node.attribute("close").unwrap_or(")");
            let kids = elem_children(node);
            emit_delim(open, close, &kids, out);
        }
        "mtable" => {
            let rows: Vec<Node> = elem_children(node)
                .into_iter()
                .filter(|r| r.tag_name().name() == "mtr" || r.tag_name().name() == "mlabeledtr")
                .collect();
            let max_cols = rows
                .iter()
                .map(|r| elem_children(*r).iter().filter(|c| c.tag_name().name() == "mtd").count())
                .max()
                .unwrap_or(1);
            out.push_str("<m:m><m:mPr><m:mcs><m:mc><m:mcPr>");
            out.push_str(&format!(r#"<m:count m:val="{max_cols}"/><m:mcJc m:val="center"/>"#));
            out.push_str("</m:mcPr></m:mc></m:mcs></m:mPr>");
            for row in rows {
                out.push_str("<m:mr>");
                for cell in elem_children(row) {
                    if cell.tag_name().name() == "mtd" {
                        out.push_str("<m:e>");
                        emit_children(cell, out);
                        out.push_str("</m:e>");
                    }
                }
                out.push_str("</m:mr>");
            }
            out.push_str("</m:m>");
        }
        _ => emit_children(node, out),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_ns_and_chem_to_omml() {
        let ns = latex_to_omml(
            r"\rho \left( \frac{\partial \mathbf{u}}{\partial t} + (\mathbf{u} \cdot \nabla)\mathbf{u} \right) = -\nabla p + \mu \nabla^2 \mathbf{u}",
        )
        .unwrap();
        assert!(ns.contains("<m:f>"));
        assert!(ns.contains("<m:d>"));
        assert!(ns.contains("<m:sSup>"));
        assert!(ns.contains(r#"<m:sty m:val="b"/>"#));

        let chem = latex_to_omml(r"\ce{2H2 + O2 -> 2H2O}").unwrap();
        assert!(chem.contains("<m:nor/>"));
        assert!(chem.contains("<m:sSub>"));
    }
}
