//! Native PowerPoint (.pptx) OOXML equation insertion, selection reading, and batch formatting.
use crate::docx_ops::ListedEquation;
use crate::omml_format::format_math_slide;
use crate::omml_to_latex::{omml_plain_text, omml_to_latex};
use once_cell::sync::Lazy;
use regex::Regex;
use sha2::{Digest, Sha256};
use std::fs::File;
use std::io::{Read, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

static RE_OMATH: Lazy<Regex> = Lazy::new(|| Regex::new(r"(?s)<m:oMath\b[^>]*>.*?</m:oMath>").unwrap());

const PPTX_CONTENT_TYPES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
</Types>"#;

const PPTX_ROOT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"#;

const PPTX_PRES_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>"#;

const PPTX_PRES_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"#;

fn build_math_shape(shape_id: u32, omml: &str, x_in: f64, y_in: f64) -> String {
    let x = (x_in.max(0.0) * 914400.0) as i64;
    let y = (y_in.max(0.0) * 914400.0) as i64;
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="Equation {shape_id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="6400800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m><m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">{omml}</m:oMathPara></a14:m></mc:Choice></mc:AlternateContent></a:p></p:txBody></p:sp>"#
    )
}

fn minimal_slide(shape_xml: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shape_xml}</p:spTree></p:cSld>
</p:sld>"#
    )
}

fn read_pptx(source: &Path) -> Result<Vec<(String, Vec<u8>)>, String> {
    let file = File::open(source).map_err(|e| format!("无法打开演示文稿 {}: {e}", source.display()))?;
    let mut zip = ZipArchive::new(file).map_err(|e| format!("无效的 .pptx 压缩包：{e}"))?;
    let mut entries = Vec::with_capacity(zip.len());
    for i in 0..zip.len() {
        let mut item = zip.by_index(i).map_err(|e| e.to_string())?;
        let mut buf = Vec::new();
        item.read_to_end(&mut buf).map_err(|e| e.to_string())?;
        entries.push((item.name().to_string(), buf));
    }
    Ok(entries)
}

fn write_pptx(output: &Path, entries: &[(String, Vec<u8>)]) -> Result<(), String> {
    if let Some(parent) = output.parent() {
        if !parent.as_os_str().is_empty() {
            std::fs::create_dir_all(parent).map_err(|e| e.to_string())?;
        }
    }
    let tmp = output.with_extension("pptx.tmp");
    {
        let file = File::create(&tmp).map_err(|e| e.to_string())?;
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
    }).map_err(|e| format!("保存演示文稿失败：{e}"))
}

pub fn insert_pptx_equation(
    source: Option<&Path>,
    output: &Path,
    raw_omml: &str,
    slide: usize,
    x_in: f64,
    y_in: f64,
    font: Option<&str>,
    font_size: Option<f64>,
) -> Result<(), String> {
    let styled = format_math_slide(raw_omml, font, font_size)?;
    let entries = if let Some(src) = source {
        let mut list = read_pptx(src)?;
        let slide_name = format!("ppt/slides/slide{}.xml", slide.max(1));
        let target = list
            .iter_mut()
            .find(|(n, _)| n == &slide_name)
            .ok_or_else(|| format!("未找到第 {slide} 页幻灯片（{slide_name}）。"))?;
        let xml = String::from_utf8(target.1.clone()).map_err(|e| e.to_string())?;
        let shape = build_math_shape(9001, &styled, x_in, y_in);
        let pos = xml
            .rfind("</p:spTree>")
            .ok_or_else(|| "幻灯片 XML 缺少 </p:spTree>。".to_string())?;
        let mut out = String::with_capacity(xml.len() + shape.len());
        out.push_str(&xml[..pos]);
        out.push_str(&shape);
        out.push_str(&xml[pos..]);
        target.1 = out.into_bytes();
        list
    } else {
        let shape = build_math_shape(2, &styled, x_in, y_in);
        vec![
            ("[Content_Types].xml".into(), PPTX_CONTENT_TYPES.as_bytes().to_vec()),
            ("_rels/.rels".into(), PPTX_ROOT_RELS.as_bytes().to_vec()),
            ("ppt/_rels/presentation.xml.rels".into(), PPTX_PRES_RELS.as_bytes().to_vec()),
            ("ppt/presentation.xml".into(), PPTX_PRES_XML.as_bytes().to_vec()),
            ("ppt/slides/slide1.xml".into(), minimal_slide(&shape).into_bytes()),
        ]
    };
    write_pptx(output, &entries)
}

pub fn insert_pptx_equation_bytes(
    source: Option<&Path>,
    raw_omml: &str,
    slide: usize,
    x_in: f64,
    y_in: f64,
    font: Option<&str>,
    font_size: Option<f64>,
) -> Result<Vec<u8>, String> {
    let tmp = tempfile::NamedTempFile::new().map_err(|e| e.to_string())?;
    insert_pptx_equation(source, tmp.path(), raw_omml, slide, x_in, y_in, font, font_size)?;
    std::fs::read(tmp.path()).map_err(|e| e.to_string())
}

pub fn list_pptx_equations(path: &Path) -> Result<Vec<ListedEquation>, String> {
    let entries = read_pptx(path)?;
    let mut out = Vec::new();
    for (name, data) in &entries {
        if !(name.starts_with("ppt/slides/slide") && name.ends_with(".xml")) {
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
                id: format!("p.{}-{}", idx + 1, &hash[..16]),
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

pub fn format_all_pptx(
    source: &Path,
    output: &Path,
    font: Option<&str>,
    font_size: Option<f64>,
) -> Result<usize, String> {
    let mut entries = read_pptx(source)?;
    let mut total = 0usize;
    for (name, data) in entries.iter_mut() {
        if !(name.starts_with("ppt/slides/slide") && name.ends_with(".xml")) {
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
            let styled = format_math_slide(m.as_str(), font, font_size)?;
            rebuilt.push_str(&styled);
            cursor = m.end();
            total += 1;
        }
        rebuilt.push_str(&xml[cursor..]);
        *data = rebuilt.into_bytes();
    }
    write_pptx(output, &entries)?;
    Ok(total)
}

pub fn read_pptx_selection_latex(folder: &Path) -> Result<String, String> {
    let entries = read_pptx(&folder.join("selection.pptx"))?;
    let mut target_slide = "ppt/slides/slide1.xml".to_string();
    let mut zone_idx = 0usize;
    let idx_path = folder.join("selection-index.json");
    if idx_path.is_file() {
        if let Ok(raw) = std::fs::read_to_string(&idx_path) {
            if let Ok(val) = serde_json::from_str::<serde_json::Value>(&raw) {
                if let Some(s) = val.get("slide").and_then(|v| v.as_u64()) {
                    target_slide = format!("ppt/slides/slide{s}.xml");
                }
                if let Some(z) = val.get("zone").and_then(|v| v.as_u64()) {
                    zone_idx = z.saturating_sub(1) as usize;
                }
            }
        }
    }
    let (_, data) = entries
        .iter()
        .find(|(n, _)| n == &target_slide)
        .ok_or_else(|| "无法读取所选幻灯片中的公式。".to_string())?;
    let xml = std::str::from_utf8(data).map_err(|e| e.to_string())?;
    let matches: Vec<_> = RE_OMATH.find_iter(xml).collect();
    let m = matches
        .get(zone_idx)
        .or_else(|| matches.first())
        .ok_or_else(|| "请选择一个 Office 原生公式。".to_string())?;
    omml_to_latex(m.as_str())
}
