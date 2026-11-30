//! Word & PowerPoint native OMML formatter:
//! - Times New Roman / Symbol / MT Extra / STIX Two Math glyph splitting
//! - Context-sensitive binary operator spacing (`<m:d grow="0">` + `<m:box opEmu="1">`)
//! - Zero-size hidden upright `<m:phant>` anchor for Word stretchy glyphs
use crate::latex_to_omml::{A_NS, M_NS, W_NS};
use crate::omml_to_latex::{is_upright_anchor_node, semantic_run_text};
use crate::symbol_fonts::{is_math_font, math_glyph, PRIMARY};
use roxmltree::{Document, Node};

const STRUCTURES: &[&str] = &[
    "acc", "bar", "borderBox", "box", "d", "eqArr", "f", "func", "groupChr", "limLow",
    "limUpp", "m", "nary", "phant", "rad", "sPre", "sSub", "sSubSup", "sSup",
];

const STRETCHY: &[&str] = &["acc", "bar", "borderBox", "groupChr", "m", "nary", "rad"];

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

fn find_child<'a, 'input>(node: Node<'a, 'input>, local: &str) -> Option<Node<'a, 'input>> {
    node.children().find(|c| c.is_element() && c.tag_name().name() == local)
}

fn attr_val<'a>(node: Node<'a, 'a>, local: &str) -> Option<&'a str> {
    node.attributes().find(|a| a.name() == local).map(|a| a.value())
}

fn prop_enabled(props: Option<Node>, local: &str) -> bool {
    let Some(p) = props else { return false };
    let Some(item) = find_child(p, local) else { return false };
    !matches!(attr_val(item, "val"), Some("0" | "false" | "off"))
}

fn is_ordinary_letter(ch: char) -> bool {
    let cp = ch as u32;
    ch.is_ascii_alphabetic() || (0x0391..=0x03C9).contains(&cp)
}

fn validate_font_size(font_size: Option<f64>) -> Result<Option<u32>, String> {
    if let Some(sz) = font_size {
        if !sz.is_finite() || !(1.0..=1638.0).contains(&sz) || (sz * 2.0).fract() != 0.0 {
            return Err("--font-size must be 1 to 1638 points in half-point steps.".into());
        }
        return Ok(Some((sz * 2.0) as u32));
    }
    Ok(None)
}

fn w_rpr_xml(font: Option<&str>, cs_override: Option<&str>, half_pts: Option<u32>, style: Option<(bool, bool)>) -> String {
    let mut s = String::from("<w:rPr>");
    if let Some(f) = font {
        let ef = escape_xml(f);
        let cs = escape_xml(cs_override.unwrap_or(f));
        s.push_str(&format!(r#"<w:rFonts w:ascii="{ef}" w:hAnsi="{ef}" w:eastAsia="{ef}" w:cs="{cs}"/>"#));
    }
    if let Some((b, i)) = style {
        if b {
            s.push_str("<w:b/>");
        } else {
            s.push_str(r#"<w:b w:val="0"/>"#);
        }
        if i {
            s.push_str("<w:i/>");
        } else {
            s.push_str(r#"<w:i w:val="0"/>"#);
        }
        s.push_str("<w:noProof/>");
    }
    if let Some(hp) = half_pts {
        s.push_str(&format!(r#"<w:sz w:val="{hp}"/><w:szCs w:val="{hp}"/>"#));
    }
    s.push_str("</w:rPr>");
    s
}

fn a_rpr_xml(font: Option<&str>, cs_override: Option<&str>, half_pts: Option<u32>, style: Option<(bool, bool)>) -> String {
    let mut attrs = String::from(r#" lang="en-US""#);
    if let Some(hp) = half_pts {
        attrs.push_str(&format!(r#" sz="{}""#, hp * 50));
    }
    if let Some((b, i)) = style {
        attrs.push_str(if b { r#" b="1""# } else { r#" b="0""# });
        attrs.push_str(if i { r#" i="1""# } else { r#" i="0""# });
    }
    let mut s = format!("<a:rPr{attrs}>");
    if let Some(f) = font {
        let ef = escape_xml(f);
        let cs = escape_xml(cs_override.unwrap_or(f));
        s.push_str(&format!(r#"<a:latin typeface="{ef}"/><a:ea typeface="{ef}"/><a:cs typeface="{cs}"/>"#));
    }
    s.push_str("</a:rPr>");
    s
}

fn run_style(run: Node) -> (bool, bool, bool) {
    // Returns (is_genuine_text, bold, italic)
    let mpr = run.children().find(|c| {
        c.is_element() && c.tag_name().name() == "rPr" && c.tag_name().namespace() == Some(M_NS)
    });
    let wpr = run.children().find(|c| {
        c.is_element() && c.tag_name().name() == "rPr" && c.tag_name().namespace() == Some(W_NS)
    });
    let is_nor = prop_enabled(mpr, "nor");
    let is_lit = prop_enabled(mpr, "lit");
    if is_nor && !is_lit {
        return (true, false, false);
    }
    if is_nor && is_lit {
        return (false, prop_enabled(wpr, "b"), prop_enabled(wpr, "i"));
    }
    let sty = mpr.and_then(|p| find_child(p, "sty")).and_then(|s| attr_val(s, "val"));
    match sty {
        Some("b") => (false, true, false),
        Some("bi") => (false, true, true),
        Some("p") => (false, false, false),
        Some("i") => (false, false, true),
        _ => (false, false, true), // default italic for variables (overridden per-char for digits/ops)
    }
}

fn char_style(ch: char, base_bold: bool, base_italic: bool, explicit_plain: bool) -> (bool, bool) {
    if explicit_plain {
        return (base_bold, false);
    }
    if is_ordinary_letter(ch) {
        (base_bold, base_italic)
    } else {
        (base_bold, false)
    }
}

fn needs_upright_anchor(root: Node, ordinary: bool) -> bool {
    if !ordinary {
        return false;
    }
    let first = root.children().find(|c| c.is_element() && !is_upright_anchor_node(*c));
    let Some(first_el) = first else { return false };
    if first_el.tag_name().name() != "r" {
        return false;
    }
    let (is_text, base_b, base_i) = run_style(first_el);
    if is_text {
        return false;
    }
    let text = semantic_run_text(first_el);
    let Some(ch) = text.chars().next() else { return false };
    let (b, i) = char_style(ch, base_b, base_i, !base_i);
    if !b && !i {
        return false;
    }
    // Check if equation contains any stretchy structure
    for d in root.descendants().filter(|n| n.is_element()) {
        let name = d.tag_name().name();
        if STRETCHY.contains(&name) {
            return true;
        }
        if name == "d" {
            let grow = find_child(d, "dPr").and_then(|p| find_child(p, "grow")).and_then(|g| attr_val(g, "val"));
            if !matches!(grow, Some("0" | "false" | "off")) {
                return true;
            }
        }
    }
    false
}

fn emit_upright_anchor(font: Option<&str>, half_pts: Option<u32>, out: &mut String) {
    let rpr = w_rpr_xml(font, None, half_pts, Some((false, false)));
    out.push_str(&format!(
        r#"<m:phant><m:phantPr><m:show m:val="0"/><m:zeroWid m:val="1"/><m:zeroAsc m:val="1"/><m:zeroDesc m:val="1"/><m:ctrlPr>{rpr}</m:ctrlPr></m:phantPr><m:e/></m:phant>"#
    ));
}

fn emit_formatted_run(
    run: Node,
    font: Option<&str>,
    half_pts: Option<u32>,
    times_style: bool,
    ordinary: bool,
    is_slide: bool,
    compact_parent: bool,
    out: &mut String,
) {
    let text = semantic_run_text(run);
    if text.is_empty() {
        return;
    }
    let (is_text, base_b, base_i) = run_style(run);
    let mpr = run.children().find(|c| {
        c.is_element() && c.tag_name().name() == "rPr" && c.tag_name().namespace() == Some(M_NS)
    });
    let explicit_plain = mpr
        .and_then(|p| find_child(p, "sty"))
        .and_then(|s| attr_val(s, "val"))
        == Some("p");

    if is_text || !ordinary {
        let rpr = if is_slide {
            a_rpr_xml(font, None, half_pts, None)
        } else {
            w_rpr_xml(font, None, half_pts, None)
        };
        out.push_str("<m:r>");
        if is_text {
            out.push_str("<m:rPr><m:nor/></m:rPr>");
        } else if let Some(p) = mpr {
            emit_raw_element(p, out);
        }
        out.push_str(&rpr);
        let preserve = text.starts_with(' ') || text.ends_with(' ');
        if preserve {
            out.push_str(&format!(r#"<m:t xml:space="preserve">{}</m:t>"#, escape_xml(&text)));
        } else {
            out.push_str(&format!("<m:t>{}</m:t>", escape_xml(&text)));
        }
        out.push_str("</m:r>");
        return;
    }

    // Ordinary text font (e.g., Times New Roman): split at (face, bold, italic, operator) boundaries
    let chars: Vec<char> = text.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        let ch = if chars[i] == '-' { '−' } else { chars[i] };

        // Box standalone '=' for proper relation spacing in ordinary fonts
        if ch == '=' && !compact_parent {
            let (face, stored) = if times_style { math_glyph('=') } else { (font.unwrap_or(PRIMARY), '=') };
            let cs = if times_style && face != PRIMARY { Some(PRIMARY) } else { None };
            let rpr = if is_slide {
                a_rpr_xml(Some(face), cs, half_pts, Some((false, false)))
            } else {
                w_rpr_xml(Some(face), cs, half_pts, Some((false, false)))
            };
            let ctrl_rpr = if is_slide {
                a_rpr_xml(font, None, half_pts, None)
            } else {
                w_rpr_xml(font, None, half_pts, None)
            };
            out.push_str(&format!(
                r#"<m:box><m:boxPr><m:opEmu m:val="1"/><m:ctrlPr>{ctrl_rpr}</m:ctrlPr></m:boxPr><m:e><m:r><m:rPr><m:lit/><m:nor/></m:rPr>{rpr}<m:t>{}</m:t></m:r></m:e></m:box>"#,
                escape_xml(&stored.to_string())
            ));
            i += 1;
            continue;
        }

        // Binary & reaction-arrow operator spacing for +, −, ·, ×, →, ⇌, etc.
        let binary_pad = if !compact_parent
            && matches!(
                ch,
                '+' | '−' | '·' | '⋅' | '×' | '→' | '←' | '↔' | '⇌' | '⇒' | '⇐' | '⇔'
            )
        {
            if ch == '−' && i == 0 && run.prev_sibling_element().is_none() {
                None // Leading unary minus
            } else if matches!(ch, '+' | '−' | '→' | '←' | '↔' | '⇌' | '⇒' | '⇐' | '⇔') {
                Some("\u{205f}")
            } else {
                Some("\u{2009}")
            }
        } else {
            None
        };

        if let Some(pad) = binary_pad {
            let (face, stored) = if times_style { math_glyph(ch) } else { (font.unwrap_or(PRIMARY), ch) };
            let cs = if times_style && face != PRIMARY { Some(PRIMARY) } else { None };
            let rpr = if is_slide {
                a_rpr_xml(Some(face), cs, half_pts, Some((false, false)))
            } else {
                w_rpr_xml(Some(face), cs, half_pts, Some((false, false)))
            };
            let ctrl_rpr = if is_slide {
                a_rpr_xml(font, None, half_pts, None)
            } else {
                w_rpr_xml(font, None, half_pts, None)
            };
            out.push_str(&format!(
                r#"<m:d><m:dPr><m:begChr m:val="{pad}"/><m:endChr m:val="{pad}"/><m:grow m:val="0"/><m:ctrlPr>{ctrl_rpr}</m:ctrlPr></m:dPr><m:e><m:r><m:rPr><m:lit/><m:nor/></m:rPr>{rpr}<m:t>{}</m:t></m:r></m:e></m:d>"#,
                escape_xml(&stored.to_string())
            ));
            i += 1;
            continue;
        }

        let (b, it) = char_style(ch, base_b, base_i, explicit_plain);
        let (face, stored) = if times_style {
            math_glyph(ch)
        } else {
            (font.unwrap_or(PRIMARY), ch)
        };
        let mut group = String::new();
        group.push(stored);
        i += 1;
        while i < chars.len() {
            let next_ch = if chars[i] == '-' { '−' } else { chars[i] };
            if !compact_parent && matches!(next_ch, '=' | '+' | '−' | '·' | '⋅' | '×') {
                break;
            }
            let (nb, nit) = char_style(next_ch, base_b, base_i, explicit_plain);
            let (nface, nstored) = if times_style {
                math_glyph(next_ch)
            } else {
                (font.unwrap_or(PRIMARY), next_ch)
            };
            if nface == face && nb == b && nit == it {
                group.push(nstored);
                i += 1;
            } else {
                break;
            }
        }
        let cs = if times_style && face != PRIMARY { Some(PRIMARY) } else { None };
        let rpr = if is_slide {
            a_rpr_xml(Some(face), cs, half_pts, Some((b, it)))
        } else {
            w_rpr_xml(Some(face), cs, half_pts, Some((b, it)))
        };
        let preserve = group.starts_with(' ') || group.ends_with(' ');
        if preserve {
            out.push_str(&format!(
                r#"<m:r><m:rPr><m:lit/><m:nor/></m:rPr>{rpr}<m:t xml:space="preserve">{}</m:t></m:r>"#,
                escape_xml(&group)
            ));
        } else {
            out.push_str(&format!(
                "<m:r><m:rPr><m:lit/><m:nor/></m:rPr>{rpr}<m:t>{}</m:t></m:r>",
                escape_xml(&group)
            ));
        }
    }
}

fn emit_raw_element(node: Node, out: &mut String) {
    let prefix = match node.tag_name().namespace() {
        Some(M_NS) => "m:",
        Some(W_NS) => "w:",
        Some(A_NS) => "a:",
        _ => "",
    };
    let name = node.tag_name().name();
    out.push('<');
    out.push_str(prefix);
    out.push_str(name);
    for attr in node.attributes() {
        let ap = match attr.namespace() {
            Some(M_NS) => "m:",
            Some(W_NS) => "w:",
            Some(A_NS) => "a:",
            Some("http://www.w3.org/XML/1998/namespace") => "xml:",
            _ => "",
        };
        out.push(' ');
        out.push_str(ap);
        out.push_str(attr.name());
        out.push_str("=\"");
        out.push_str(&escape_xml(attr.value()));
        out.push('"');
    }
    if !node.has_children() {
        out.push_str("/>");
        return;
    }
    out.push('>');
    for child in node.children() {
        if child.is_element() {
            emit_raw_element(child, out);
        } else if child.is_text() {
            if let Some(t) = child.text() {
                out.push_str(&escape_xml(t));
            }
        }
    }
    out.push_str("</");
    out.push_str(prefix);
    out.push_str(name);
    out.push('>');
}

fn emit_formatted_node(
    node: Node,
    font: Option<&str>,
    half_pts: Option<u32>,
    times_style: bool,
    ordinary: bool,
    is_slide: bool,
    compact: bool,
    out: &mut String,
) {
    let name = node.tag_name().name();
    if is_upright_anchor_node(node) {
        return;
    }
    // Unwrap existing spacing delimiters & opEmu boxes before re-formatting cleanly
    if name == "box" && prop_enabled(find_child(node, "boxPr"), "opEmu") {
        if let Some(e) = find_child(node, "e") {
            for c in e.children().filter(|n| n.is_element()) {
                emit_formatted_node(c, font, half_pts, times_style, ordinary, is_slide, compact, out);
            }
        }
        return;
    }
    if name == "d" {
        let props = find_child(node, "dPr");
        let grow = props.and_then(|p| find_child(p, "grow")).and_then(|g| attr_val(g, "val"));
        let beg = props.and_then(|p| find_child(p, "begChr")).and_then(|b| attr_val(b, "val"));
        if matches!(grow, Some("0")) && matches!(beg, Some("\u{205f}" | "\u{2009}" | "\u{200a}" | "")) {
            if let Some(e) = find_child(node, "e") {
                for c in e.children().filter(|n| n.is_element()) {
                    emit_formatted_node(c, font, half_pts, times_style, ordinary, is_slide, compact, out);
                }
            }
            return;
        }
    }
    if name == "r" {
        emit_formatted_run(node, font, half_pts, times_style, ordinary, is_slide, compact, out);
        return;
    }

    // Convert labeled reaction arrows (<m:limUpp>/<m:limLow> over →, ⇌, etc.) into Word's native
    // extensible arrow (<m:groupChr> with vertJc matching pos so the arrow aligns on the math axis)
    // and wrap in symmetric medium math space.
    if !compact && matches!(name, "limUpp" | "limLow") {
        let arrow_char = find_child(node, "e").and_then(|e| {
            let mut found = None;
            for n in e.descendants().filter(|n| n.is_element() && n.tag_name().name() == "r") {
                let t = semantic_run_text(n);
                let trimmed = t.trim();
                let mut cs = trimmed.chars();
                if let (Some(c), None) = (cs.next(), cs.next()) {
                    if matches!(c, '→' | '←' | '↔' | '⇌' | '⇒' | '⇐' | '⇔') {
                        found = Some(c);
                    }
                }
            }
            found
        });
        if let (Some(arrow), Some(lim)) = (arrow_char, find_child(node, "lim")) {
            let pos = if name == "limUpp" { "bot" } else { "top" };
            let ctrl_rpr = if is_slide {
                a_rpr_xml(font, None, half_pts, None)
            } else {
                w_rpr_xml(font, None, half_pts, None)
            };
            let pad_rpr = if is_slide {
                a_rpr_xml(font, None, half_pts, Some((false, false)))
            } else {
                w_rpr_xml(font, None, half_pts, Some((false, false)))
            };
            let pad_run = format!(
                r#"<m:r><m:rPr><m:lit/><m:nor/></m:rPr>{pad_rpr}<m:t xml:space="preserve">&#x2009;</m:t></m:r>"#
            );
            out.push_str(&format!(
                r#"<m:d><m:dPr><m:begChr m:val="&#x205f;"/><m:endChr m:val="&#x205f;"/><m:grow m:val="0"/><m:ctrlPr>{ctrl_rpr}</m:ctrlPr></m:dPr><m:e><m:groupChr><m:groupChrPr><m:chr m:val="{}"/><m:pos m:val="{pos}"/><m:vertJc m:val="{pos}"/><m:ctrlPr>{ctrl_rpr}</m:ctrlPr></m:groupChrPr><m:e>{pad_run}"#,
                escape_xml(&arrow.to_string())
            ));
            for lc in lim.children().filter(|c| c.is_element()) {
                emit_formatted_node(lc, font, half_pts, times_style, ordinary, is_slide, true, out);
            }
            out.push_str(&format!("{pad_run}</m:e></m:groupChr></m:e></m:d>"));
            return;
        }
    }

    // Preserve symmetric medium math space around existing extensible arrow <m:groupChr> on restyle
    if !compact && name == "groupChr" {
        let chr = find_child(node, "groupChrPr")
            .and_then(|p| find_child(p, "chr"))
            .and_then(|c| attr_val(c, "val"))
            .unwrap_or("");
        if chr.chars().any(|c| matches!(c, '→' | '←' | '↔' | '⇌' | '⇒' | '⇐' | '⇔')) {
            let ctrl_rpr = if is_slide {
                a_rpr_xml(font, None, half_pts, None)
            } else {
                w_rpr_xml(font, None, half_pts, None)
            };
            out.push_str(&format!(
                r#"<m:d><m:dPr><m:begChr m:val="&#x205f;"/><m:endChr m:val="&#x205f;"/><m:grow m:val="0"/><m:ctrlPr>{ctrl_rpr}</m:ctrlPr></m:dPr><m:e>"#
            ));
            emit_formatted_node(node, font, half_pts, times_style, ordinary, is_slide, true, out);
            out.push_str("</m:e></m:d>");
            return;
        }
    }

    let child_compact = compact || matches!(name, "sub" | "sup" | "lim" | "deg" | "fName");
    let is_structure = STRUCTURES.contains(&name);
    let pr_name = format!("{name}Pr");

    out.push_str("<m:");
    out.push_str(name);
    for attr in node.attributes() {
        let ap = match attr.namespace() {
            Some(M_NS) => "m:",
            Some(W_NS) => "w:",
            _ => "",
        };
        out.push_str(&format!(r#" {ap}{}="{}""#, attr.name(), escape_xml(attr.value())));
    }
    out.push('>');

    let ctrl_rpr = if is_slide {
        a_rpr_xml(font, None, half_pts, None)
    } else {
        w_rpr_xml(font, None, half_pts, None)
    };

    let has_pr = is_structure && find_child(node, &pr_name).is_some();
    if is_structure && !has_pr {
        out.push_str(&format!("<m:{pr_name}><m:ctrlPr>{ctrl_rpr}</m:ctrlPr></m:{pr_name}>"));
    }

    for child in node.children().filter(|c| c.is_element()) {
        let cname = child.tag_name().name();
        if is_structure && cname == pr_name {
            out.push_str(&format!("<m:{pr_name}>"));
            for pc in child.children().filter(|c| c.is_element()) {
                if pc.tag_name().name() != "ctrlPr" {
                    emit_raw_element(pc, out);
                }
            }
            out.push_str(&format!("<m:ctrlPr>{ctrl_rpr}</m:ctrlPr></m:{pr_name}>"));
        } else {
            emit_formatted_node(child, font, half_pts, times_style, ordinary, is_slide, child_compact, out);
        }
    }

    out.push_str("</m:");
    out.push_str(name);
    out.push('>');
}

/// Format an `<m:oMath>` XML string for Microsoft Word.
pub fn format_math_word(omml_xml: &str, font: Option<&str>, font_size: Option<f64>) -> Result<String, String> {
    format_math_inner(omml_xml, font, font_size, false)
}

/// Format an `<m:oMath>` XML string for Microsoft PowerPoint.
pub fn format_math_slide(omml_xml: &str, font: Option<&str>, font_size: Option<f64>) -> Result<String, String> {
    format_math_inner(omml_xml, font, font_size, true)
}

fn format_math_inner(
    omml_xml: &str,
    font: Option<&str>,
    font_size: Option<f64>,
    is_slide: bool,
) -> Result<String, String> {
    let clean_font = font.map(str::trim).filter(|s| !s.is_empty());
    let half_pts = validate_font_size(font_size)?;
    let wrapped = crate::omml_to_latex::wrap_omml_namespaces(omml_xml);
    let doc = Document::parse(&wrapped).map_err(|e| format!("OMML 解析失败：{e}"))?;
    let root = doc
        .root_element()
        .first_element_child()
        .ok_or_else(|| "OMML 片段为空。".to_string())?;

    let times_style = clean_font.map(|f| f.eq_ignore_ascii_case(PRIMARY)).unwrap_or(false);
    let ordinary = clean_font.map(|f| times_style || !is_math_font(f)).unwrap_or(false);

    let mut out = String::with_capacity(omml_xml.len() * 2);
    if is_slide {
        out.push_str(&format!(r#"<m:oMath xmlns:m="{M_NS}" xmlns:a="{A_NS}">"#));
    } else {
        out.push_str(&format!(r#"<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">"#));
    }
    if !is_slide && needs_upright_anchor(root, ordinary) {
        emit_upright_anchor(clean_font, half_pts, &mut out);
    }
    for child in root.children().filter(|c| c.is_element()) {
        emit_formatted_node(child, clean_font, half_pts, times_style, ordinary, is_slide, false, &mut out);
    }
    out.push_str("</m:oMath>");
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::latex_to_omml::latex_to_omml;
    use crate::omml_to_latex::omml_to_latex;

    #[test]
    fn test_word_format_upright_anchor_and_round_trip() {
        let raw = latex_to_omml(r"\rho\left(\frac{\partial \mathbf{u}}{\partial t}\right) = -\nabla p").unwrap();
        let styled = format_math_word(&raw, Some("Times New Roman"), Some(12.0)).unwrap();
        assert!(styled.contains(r#"<m:show m:val="0"/>"#));
        assert!(styled.contains(r#"w:ascii="Symbol""#));
        assert!(styled.contains(r#"<m:opEmu m:val="1"/>"#));
        let back = omml_to_latex(&styled).unwrap();
        assert!(!back.contains("\\phantom"));
        assert!(back.contains("\\rho"));
        assert!(back.contains("\\mathbf{u}"));
    }
}
