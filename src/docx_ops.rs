//! Native Word (.docx) OOXML equation insertion, chapter numbering, cross-references,
//! in-place editing, and batch formatting.
use crate::omml_format::format_math_word;
use crate::omml_to_latex::{omml_plain_text, omml_to_latex};
use once_cell::sync::Lazy;
use regex::Regex;
use serde::Serialize;
use sha2::{Digest, Sha256};
use std::collections::HashMap;
use std::fs::File;
use std::io::{Cursor, Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

const MINIMAL_CONTENT_TYPES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"#;

const MINIMAL_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#;

const MINIMAL_DOC_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#;

const MINIMAL_DOCUMENT_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>"#;

static RE_OMATH: Lazy<Regex> = Lazy::new(|| Regex::new(r"(?s)<m:oMath\b[^>]*>.*?</m:oMath>").unwrap());
static RE_BOOKMARK_ID: Lazy<Regex> = Lazy::new(|| Regex::new(r#"<w:bookmarkStart\b[^>]*w:id="(\d+)""#).unwrap());
static RE_BOOKMARK_NAME: Lazy<Regex> = Lazy::new(|| Regex::new(r#"<w:bookmarkStart\b[^>]*w:name="([^"]+)""#).unwrap());
static RE_FLDSIMPLE_EQ: Lazy<Regex> = Lazy::new(|| {
    Regex::new(r#"(?s)<w:fldSimple\b[^>]*w:instr="([^"]*\bSEQ\s+Equation\b[^"]*)"[^>]*>(.*?)</w:fldSimple>"#).unwrap()
});

#[derive(Debug, Clone, Default)]
pub struct WordInsertOptions {
    pub paragraph: Option<usize>,
    pub layout: String, // "inline" | "display"
    pub numbered: bool,
    pub font: Option<String>,
    pub font_size: Option<f64>,
    pub chapter: Option<String>, // e.g. "1", "2", "heading1"
    pub chapter_sep: String,     // "." or "-"
    pub label: Option<String>,   // bookmark name
}

#[derive(Debug, Clone, Serialize)]
pub struct ListedEquation {
    pub id: String,
    pub part: String,
    pub index: usize,
    pub latex: String,
    pub text: String,
    pub number: Option<String>,
    pub bookmark: Option<String>,
}

fn escape_xml(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

pub fn sanitize_bookmark(raw: &str) -> String {
    let mut out = String::new();
    for ch in raw.trim().chars() {
        if ch.is_ascii_alphanumeric() || ch == '_' {
            out.push(ch);
        } else if matches!(ch, ':' | '-' | '.' | ' ') {
            out.push('_');
        }
    }
    if out.is_empty() || out.chars().next().unwrap().is_ascii_digit() {
        format!("EQ_{out}")
    } else {
        out
    }
}

fn next_bookmark_id(doc_xml: &str) -> u32 {
    RE_BOOKMARK_ID
        .captures_iter(doc_xml)
        .filter_map(|c| c[1].parse::<u32>().ok())
        .max()
        .map(|m| m + 1)
        .unwrap_or(1)
}

fn styled_run_xml(text: &str, font: Option<&str>, font_size: Option<f64>) -> String {
    let mut rpr = String::new();
    if font.is_some() || font_size.is_some() {
        rpr.push_str("<w:rPr>");
        if let Some(f) = font {
            let ef = escape_xml(f);
            rpr.push_str(&format!(r#"<w:rFonts w:ascii="{ef}" w:hAnsi="{ef}" w:eastAsia="{ef}" w:cs="{ef}"/>"#));
        }
        if let Some(sz) = font_size {
            let hp = (sz * 2.0) as u32;
            rpr.push_str(&format!(r#"<w:sz w:val="{hp}"/><w:szCs w:val="{hp}"/>"#));
        }
        rpr.push_str("</w:rPr>");
    }
    format!(r#"<w:r>{rpr}<w:t xml:space="preserve">{}</w:t></w:r>"#, escape_xml(text))
}

fn fld_simple_xml(instr: &str, cached: Option<&str>, font: Option<&str>, font_size: Option<f64>) -> String {
    let inner = cached.map(|c| styled_run_xml(c, font, font_size)).unwrap_or_default();
    format!(r#"<w:fldSimple w:instr="{}" w:dirty="true">{inner}</w:fldSimple>"#, escape_xml(instr))
}

fn parse_heading_level(chapter: Option<&str>) -> Option<u32> {
    let s = chapter?.trim().to_ascii_lowercase();
    if s == "heading" || s == "heading1" {
        return Some(1);
    }
    if let Some(rest) = s.strip_prefix("heading") {
        if let Ok(n) = rest.parse::<u32>() {
            if (1..=9).contains(&n) {
                return Some(n);
            }
        }
    }
    None
}

fn build_display_para(omml: &str) -> String {
    format!(
        r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr><m:oMathPara><m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>{omml}</m:oMathPara></w:p>"#
    )
}

fn build_numbered_table(
    omml: &str,
    opts: &WordInsertOptions,
    bm_id: u32,
    eq_num_cache: usize,
    chap_num_cache: usize,
) -> String {
    let f = opts.font.as_deref();
    let sz = opts.font_size;
    let sep = if opts.chapter_sep.is_empty() { "." } else { &opts.chapter_sep };
    let display = build_display_para(omml);
    let heading_lvl = parse_heading_level(opts.chapter.as_deref());

    let mut num_xml = String::new();
    if let Some(ch_raw) = opts.chapter.as_deref() {
        if heading_lvl.is_none() {
            if let Ok(explicit_ch) = ch_raw.trim().parse::<usize>() {
                if eq_num_cache == 1 {
                    num_xml.push_str(&fld_simple_xml(&format!(" SEQ Chapter \\r {explicit_ch} \\h "), None, f, sz));
                    num_xml.push_str(&fld_simple_xml(" SEQ Equation \\r 0 \\h ", None, f, sz));
                }
            }
        }
    }

    let bm_name = opts
        .label
        .as_deref()
        .map(sanitize_bookmark)
        .unwrap_or_else(|| format!("EQ_{bm_id}"));

    num_xml.push_str(&format!(r#"<w:bookmarkStart w:id="{bm_id}" w:name="{}"/>"#, escape_xml(&bm_name)));
    num_xml.push_str(&styled_run_xml("(", f, sz));
    if let Some(lvl) = heading_lvl {
        num_xml.push_str(&fld_simple_xml(&format!(" STYLEREF {lvl} \\s \\* MERGEFORMAT "), Some(&chap_num_cache.to_string()), f, sz));
        num_xml.push_str(&styled_run_xml(sep, f, sz));
        num_xml.push_str(&fld_simple_xml(&format!(" SEQ Equation \\* ARABIC \\s {lvl} \\* MERGEFORMAT "), Some(&eq_num_cache.to_string()), f, sz));
    } else if opts.chapter.is_some() {
        num_xml.push_str(&fld_simple_xml(" SEQ Chapter \\c \\* ARABIC \\* MERGEFORMAT ", Some(&chap_num_cache.to_string()), f, sz));
        num_xml.push_str(&styled_run_xml(sep, f, sz));
        num_xml.push_str(&fld_simple_xml(" SEQ Equation \\* ARABIC \\* MERGEFORMAT ", Some(&eq_num_cache.to_string()), f, sz));
    } else {
        num_xml.push_str(&fld_simple_xml(" SEQ Equation \\* ARABIC \\* MERGEFORMAT ", Some(&eq_num_cache.to_string()), f, sz));
    }
    num_xml.push_str(&styled_run_xml(")", f, sz));
    num_xml.push_str(&format!(r#"<w:bookmarkEnd w:id="{bm_id}"/>"#));

    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="1250"/><w:gridCol w:w="7500"/><w:gridCol w:w="1250"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="625" w:type="pct"/><w:vAlign w:val="center"/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w="3750" w:type="pct"/><w:vAlign w:val="center"/></w:tcPr>{display}</w:tc><w:tc><w:tcPr><w:tcW w:w="625" w:type="pct"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:jc w:val="right"/></w:pPr>{num_xml}</w:p></w:tc></w:tr></w:tbl>"#
    )
}

fn read_docx_entries(source: Option<&Path>) -> Result<Vec<(String, Vec<u8>)>, String> {
    if let Some(path) = source {
        let file = File::open(path).map_err(|e| format!("无法打开文档 {}: {e}", path.display()))?;
        let mut zip = ZipArchive::new(file).map_err(|e| format!("无效的 .docx 压缩包：{e}"))?;
        let mut entries = Vec::with_capacity(zip.len());
        for i in 0..zip.len() {
            let mut item = zip.by_index(i).map_err(|e| e.to_string())?;
            let mut buf = Vec::new();
            item.read_to_end(&mut buf).map_err(|e| e.to_string())?;
            entries.push((item.name().to_string(), buf));
        }
        Ok(entries)
    } else {
        Ok(vec![
            ("[Content_Types].xml".into(), MINIMAL_CONTENT_TYPES.as_bytes().to_vec()),
            ("_rels/.rels".into(), MINIMAL_RELS.as_bytes().to_vec()),
            ("word/_rels/document.xml.rels".into(), MINIMAL_DOC_RELS.as_bytes().to_vec()),
            ("word/document.xml".into(), MINIMAL_DOCUMENT_XML.as_bytes().to_vec()),
        ])
    }
}

fn write_docx_entries(output: &Path, entries: &[(String, Vec<u8>)]) -> Result<(), String> {
    if let Some(parent) = output.parent() {
        if !parent.as_os_str().is_empty() {
            std::fs::create_dir_all(parent).map_err(|e| e.to_string())?;
        }
    }
    let tmp = output.with_extension("docx.tmp");
    {
        let file = File::create(&tmp).map_err(|e| format!("无法写入文件 {}: {e}", tmp.display()))?;
        let mut writer = ZipWriter::new(file);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        for (name, data) in entries {
            writer.start_file(name, opts).map_err(|e| e.to_string())?;
            writer.write_all(data).map_err(|e| e.to_string())?;
        }
        writer.finish().map_err(|e| e.to_string())?;
    }
    std::fs::rename(&tmp, output).or_else(|_| {
        std::fs::copy(&tmp, output).and_then(|_| std::fs::remove_file(&tmp))
    }).map_err(|e| format!("保存文档失败：{e}"))
}

pub fn write_docx_bytes(entries: &[(String, Vec<u8>)]) -> Result<Vec<u8>, String> {
    let mut buf = Cursor::new(Vec::new());
    {
        let mut writer = ZipWriter::new(&mut buf);
        let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
        for (name, data) in entries {
            writer.start_file(name, opts).map_err(|e| e.to_string())?;
            writer.write_all(data).map_err(|e| e.to_string())?;
        }
        writer.finish().map_err(|e| e.to_string())?;
    }
    Ok(buf.into_inner())
}

fn insert_block_into_body(doc_xml: &str, block: &str, _paragraph: Option<usize>) -> Result<String, String> {
    if let Some(pos) = doc_xml.rfind("<w:sectPr") {
        let mut out = String::with_capacity(doc_xml.len() + block.len());
        out.push_str(&doc_xml[..pos]);
        out.push_str(block);
        out.push_str(&doc_xml[pos..]);
        return Ok(out);
    }
    if let Some(pos) = doc_xml.rfind("</w:body>") {
        let mut out = String::with_capacity(doc_xml.len() + block.len());
        out.push_str(&doc_xml[..pos]);
        out.push_str(block);
        out.push_str(&doc_xml[pos..]);
        return Ok(out);
    }
    Err("word/document.xml 缺少 </w:body> 标签。".into())
}

pub fn insert_word_equation(
    source: Option<&Path>,
    output: &Path,
    raw_omml: &str,
    opts: &WordInsertOptions,
) -> Result<String, String> {
    let formatted = format_math_word(raw_omml, opts.font.as_deref(), opts.font_size)?;
    let mut entries = read_docx_entries(source)?;
    let doc_entry = entries
        .iter_mut()
        .find(|(n, _)| n == "word/document.xml")
        .ok_or_else(|| "文档缺少 word/document.xml。".to_string())?;
    let doc_xml = String::from_utf8(doc_entry.1.clone()).map_err(|e| e.to_string())?;

    let is_numbered = opts.numbered || opts.chapter.is_some();
    let bm_id = next_bookmark_id(&doc_xml);
    let existing_eqs = RE_FLDSIMPLE_EQ.find_iter(&doc_xml).count();
    let chap_num = opts
        .chapter
        .as_deref()
        .and_then(|c| c.parse::<usize>().ok())
        .unwrap_or(1);

    let block = if is_numbered {
        build_numbered_table(&formatted, opts, bm_id, existing_eqs + 1, chap_num)
    } else if opts.layout == "inline" {
        format!(r#"<w:p>{formatted}<w:r><w:t xml:space="preserve"> </w:t></w:r></w:p>"#)
    } else {
        build_display_para(&formatted)
    };

    let updated = insert_block_into_body(&doc_xml, &block, opts.paragraph)?;
    doc_entry.1 = updated.into_bytes();
    write_docx_entries(output, &entries)?;
    Ok(format!("EQ_{bm_id}"))
}

pub fn insert_word_equation_bytes(
    source: Option<&Path>,
    raw_omml: &str,
    opts: &WordInsertOptions,
) -> Result<Vec<u8>, String> {
    let formatted = format_math_word(raw_omml, opts.font.as_deref(), opts.font_size)?;
    let mut entries = read_docx_entries(source)?;
    let doc_entry = entries
        .iter_mut()
        .find(|(n, _)| n == "word/document.xml")
        .ok_or_else(|| "文档缺少 word/document.xml。".to_string())?;
    let doc_xml = String::from_utf8(doc_entry.1.clone()).map_err(|e| e.to_string())?;

    let is_numbered = opts.numbered || opts.chapter.is_some();
    let bm_id = next_bookmark_id(&doc_xml);
    let existing_eqs = RE_FLDSIMPLE_EQ.find_iter(&doc_xml).count();
    let chap_num = opts.chapter.as_deref().and_then(|c| c.parse::<usize>().ok()).unwrap_or(1);

    let block = if is_numbered {
        build_numbered_table(&formatted, opts, bm_id, existing_eqs + 1, chap_num)
    } else if opts.layout == "inline" {
        format!(r#"<w:p>{formatted}<w:r><w:t xml:space="preserve"> </w:t></w:r></w:p>"#)
    } else {
        build_display_para(&formatted)
    };

    let updated = insert_block_into_body(&doc_xml, &block, opts.paragraph)?;
    doc_entry.1 = updated.into_bytes();
    write_docx_bytes(&entries)
}

pub fn insert_chapter_break(
    source: &Path,
    output: &Path,
    chapter: Option<usize>,
    paragraph: Option<usize>,
) -> Result<(), String> {
    let mut entries = read_docx_entries(Some(source))?;
    let doc_entry = entries
        .iter_mut()
        .find(|(n, _)| n == "word/document.xml")
        .ok_or_else(|| "文档缺少 word/document.xml。".to_string())?;
    let doc_xml = String::from_utf8(doc_entry.1.clone()).map_err(|e| e.to_string())?;
    let chap_instr = match chapter {
        Some(n) => format!(" SEQ Chapter \\r {n} \\h "),
        None => " SEQ Chapter \\h ".to_string(),
    };
    let block = format!(
        "<w:p>{}{}</w:p>",
        fld_simple_xml(&chap_instr, None, None, None),
        fld_simple_xml(" SEQ Equation \\r 0 \\h ", None, None, None),
    );
    let updated = insert_block_into_body(&doc_xml, &block, paragraph)?;
    doc_entry.1 = updated.into_bytes();
    write_docx_entries(output, &entries)
}

pub fn insert_reference(
    source: &Path,
    output: &Path,
    target_label: &str,
    paragraph: Option<usize>,
    prefix: &str,
    suffix: &str,
) -> Result<String, String> {
    let mut entries = read_docx_entries(Some(source))?;
    let doc_entry = entries
        .iter_mut()
        .find(|(n, _)| n == "word/document.xml")
        .ok_or_else(|| "文档缺少 word/document.xml。".to_string())?;
    let doc_xml = String::from_utf8(doc_entry.1.clone()).map_err(|e| e.to_string())?;

    let clean = sanitize_bookmark(target_label);
    let bookmarks: Vec<String> = RE_BOOKMARK_NAME.captures_iter(&doc_xml).map(|c| c[1].to_string()).collect();
    let resolved = bookmarks
        .iter()
        .find(|b| b.eq_ignore_ascii_case(target_label) || b.eq_ignore_ascii_case(&clean))
        .cloned()
        .ok_or_else(|| format!("文档中未找到书签「{target_label}」。"))?;

    let mut runs = String::new();
    if !prefix.is_empty() {
        runs.push_str(&styled_run_xml(prefix, None, None));
    }
    runs.push_str(&fld_simple_xml(&format!(" REF {resolved} \\h "), Some("(?)"), None, None));
    if !suffix.is_empty() {
        runs.push_str(&styled_run_xml(suffix, None, None));
    }
    let block = format!("<w:p>{runs}</w:p>");
    let updated = insert_block_into_body(&doc_xml, &block, paragraph)?;
    doc_entry.1 = updated.into_bytes();
    write_docx_entries(output, &entries)?;
    Ok(resolved)
}

pub fn list_word_equations(path: &Path) -> Result<Vec<ListedEquation>, String> {
    let entries = read_docx_entries(Some(path))?;
    let mut out = Vec::new();
    for (name, data) in &entries {
        if !(name == "word/document.xml"
            || (name.starts_with("word/header") && name.ends_with(".xml"))
            || (name.starts_with("word/footer") && name.ends_with(".xml")))
        {
            continue;
        }
        let Ok(xml) = std::str::from_utf8(data) else { continue };
        for (idx, m) in RE_OMATH.find_iter(xml).enumerate() {
            let chunk = m.as_str();
            let latex = omml_to_latex(chunk).unwrap_or_default();
            let text = omml_plain_text(chunk);
            let mut hasher = Sha256::new();
            hasher.update(format!("{name}:{idx}:{chunk}").as_bytes());
            let hash = hex::encode(hasher.finalize());
            out.push(ListedEquation {
                id: format!("w.{}-{}", idx + 1, &hash[..16]),
                part: name.clone(),
                index: idx + 1,
                latex,
                text,
                number: None,
                bookmark: None,
            });
        }
    }
    Ok(out)
}

pub fn edit_word_equation(source: &Path, output: &Path, eq_id: &str, new_omml: &str) -> Result<(), String> {
    let listed = list_word_equations(source)?;
    let target = listed
        .iter()
        .find(|e| e.id == eq_id)
        .ok_or_else(|| format!("未找到公式 ID：{eq_id}"))?;
    let mut entries = read_docx_entries(Some(source))?;
    let entry = entries
        .iter_mut()
        .find(|(n, _)| n == &target.part)
        .ok_or_else(|| format!("缺少文档部件：{}", target.part))?;
    let xml = String::from_utf8(entry.1.clone()).map_err(|e| e.to_string())?;
    let matches: Vec<_> = RE_OMATH.find_iter(&xml).collect();
    let m = matches
        .get(target.index - 1)
        .ok_or_else(|| "公式定位失败，请重新运行 list。".to_string())?;
    let styled = format_math_word(new_omml, Some("Times New Roman"), Some(12.0))?;
    let mut replaced = String::with_capacity(xml.len() + styled.len());
    replaced.push_str(&xml[..m.start()]);
    replaced.push_str(&styled);
    replaced.push_str(&xml[m.end()..]);
    entry.1 = replaced.into_bytes();
    write_docx_entries(output, &entries)
}

pub fn format_all_word(
    source: &Path,
    output: &Path,
    font: Option<&str>,
    font_size: Option<f64>,
) -> Result<usize, String> {
    let mut entries = read_docx_entries(Some(source))?;
    let mut total = 0usize;
    for (name, data) in entries.iter_mut() {
        if !(name == "word/document.xml"
            || (name.starts_with("word/header") && name.ends_with(".xml"))
            || (name.starts_with("word/footer") && name.ends_with(".xml"))
            || name == "word/footnotes.xml"
            || name == "word/endnotes.xml")
        {
            continue;
        }
        let Ok(xml) = std::str::from_utf8(data) else { continue };
        let matches: Vec<_> = RE_OMATH.find_iter(xml).collect();
        if matches.is_empty() {
            continue;
        }
        let mut rebuilt = String::with_capacity(xml.len() + 1024);
        let mut cursor = 0usize;
        for m in matches {
            rebuilt.push_str(&xml[cursor..m.start()]);
            let styled = format_math_word(m.as_str(), font, font_size)?;
            rebuilt.push_str(&styled);
            cursor = m.end();
            total += 1;
        }
        rebuilt.push_str(&xml[cursor..]);
        *data = rebuilt.into_bytes();
    }
    write_docx_entries(output, &entries)?;
    Ok(total)
}

pub fn read_word_selection_latex(selection_xml_path: &Path) -> Result<String, String> {
    let xml = std::fs::read_to_string(selection_xml_path)
        .map_err(|e| format!("无法读取选区 XML：{e}"))?;
    let matches: Vec<_> = RE_OMATH.find_iter(&xml).collect();
    if matches.len() != 1 {
        return Err("请选择一个 Office 原生公式。".into());
    }
    omml_to_latex(matches[0].as_str())
}

pub fn refresh_word_numbers(source: &Path, output: &Path) -> Result<HashMap<String, String>, String> {
    let mut entries = read_docx_entries(Some(source))?;
    let doc_entry = entries
        .iter_mut()
        .find(|(n, _)| n == "word/document.xml")
        .ok_or_else(|| "文档缺少 word/document.xml。".to_string())?;
    let xml = String::from_utf8(doc_entry.1.clone()).map_err(|e| e.to_string())?;
    // Mark all fldSimple elements dirty so Word updates SEQ / STYLEREF / REF on open
    let dirty_re = Regex::new(r#"<w:fldSimple\b([^>]*?)>"#).unwrap();
    let updated = dirty_re
        .replace_all(&xml, |caps: &regex::Captures| {
            let attrs = &caps[1];
            if attrs.contains("w:dirty=") {
                format!("<w:fldSimple{attrs}>")
            } else {
                format!(r#"<w:fldSimple{attrs} w:dirty="true">"#)
            }
        })
        .into_owned();
    doc_entry.1 = updated.into_bytes();
    write_docx_entries(output, &entries)?;
    Ok(HashMap::new())
}
