//! Word (.docx) & PowerPoint (.pptx) formula diagnostics and batch repair.
use crate::docx_ops::{format_all_word, list_word_equations, refresh_word_numbers};
use crate::pptx_ops::{format_all_pptx, list_pptx_equations};
use once_cell::sync::Lazy;
use regex::Regex;
use serde::Serialize;
use std::collections::{BTreeMap, HashSet};
use std::fs::File;
use std::io::Read;
use std::path::Path;
use zip::ZipArchive;

static RE_OMATH: Lazy<Regex> = Lazy::new(|| Regex::new(r"(?s)<m:oMath\b[^>]*>.*?</m:oMath>").unwrap());
static RE_W_FONT: Lazy<Regex> = Lazy::new(|| Regex::new(r#"w:ascii="([^"]+)""#).unwrap());
static RE_W_SZ: Lazy<Regex> = Lazy::new(|| Regex::new(r#"<w:sz\s+w:val="(\d+)""#).unwrap());
static RE_A_FONT: Lazy<Regex> = Lazy::new(|| Regex::new(r#"<a:latin\s+typeface="([^"]+)""#).unwrap());
static RE_A_SZ: Lazy<Regex> = Lazy::new(|| Regex::new(r#"<a:rPr\b[^>]*\bsz="(\d+)""#).unwrap());
static RE_OLE_EQ: Lazy<Regex> = Lazy::new(|| Regex::new(r#"(?i)Equation\.DSMT|Equation\.3|MathType"#).unwrap());
static RE_REF_FLD: Lazy<Regex> = Lazy::new(|| Regex::new(r#"REF\s+([A-Za-z_][A-Za-z0-9_]*)"#).unwrap());
static RE_BM_NAME: Lazy<Regex> = Lazy::new(|| Regex::new(r#"<w:bookmarkStart\b[^>]*w:name="([^"]+)""#).unwrap());
static RE_SEQ_EQ: Lazy<Regex> = Lazy::new(|| {
    Regex::new(r#"(?:w:instr="([^"]*\bSEQ\s+Equation\b[^"]*)"|<w:instrText\b[^>]*>([^<]*\bSEQ\s+Equation\b[^<]*)</w:instrText>)"#).unwrap()
});

#[derive(Debug, Clone, Serialize)]
pub struct DiagnosticIssue {
    pub code: String,
    pub severity: String, // "error" | "warning" | "info"
    pub message: String,
    #[serde(rename = "autoFixable")]
    pub auto_fixable: bool,
}

#[derive(Debug, Clone, Serialize)]
pub struct DiagnosticSummary {
    #[serde(rename = "nativeEquations")]
    pub native_equations: usize,
    #[serde(rename = "legacyOleEquations")]
    pub legacy_ole_equations: usize,
    #[serde(rename = "imageEquationHints")]
    pub image_equation_hints: usize,
    #[serde(rename = "numberedEquations")]
    pub numbered_equations: usize,
    #[serde(rename = "crossReferences")]
    pub cross_references: usize,
    pub errors: usize,
    pub warnings: usize,
    pub info: usize,
    #[serde(rename = "autoFixable")]
    pub auto_fixable: usize,
    #[serde(rename = "fontDistribution")]
    pub font_distribution: BTreeMap<String, usize>,
    #[serde(rename = "sizeDistribution")]
    pub size_distribution: BTreeMap<String, usize>,
}

#[derive(Debug, Clone, Serialize)]
pub struct DiagnoseReport {
    pub ok: bool,
    pub file: String,
    pub host: String,
    pub summary: DiagnosticSummary,
    pub issues: Vec<DiagnosticIssue>,
    pub equations: Vec<crate::docx_ops::ListedEquation>,
}

pub fn diagnose_file(
    path: &Path,
    target_font: Option<&str>,
    target_size: Option<f64>,
) -> Result<DiagnoseReport, String> {
    let ext = path
        .extension()
        .and_then(|s| s.to_str())
        .map(|s| s.to_ascii_lowercase())
        .unwrap_or_default();
    let is_word = match ext.as_str() {
        "docx" => true,
        "pptx" => false,
        _ => return Err("仅支持诊断 .docx 或 .pptx 文档。".into()),
    };

    let equations = if is_word {
        list_word_equations(path)?
    } else {
        list_pptx_equations(path)?
    };

    let file = File::open(path).map_err(|e| format!("无法打开文档：{e}"))?;
    let mut zip = ZipArchive::new(file).map_err(|e| format!("无效文档压缩包：{e}"))?;

    let mut issues = Vec::new();
    let mut font_dist: BTreeMap<String, usize> = BTreeMap::new();
    let mut size_dist: BTreeMap<String, usize> = BTreeMap::new();
    let mut legacy_ole = 0usize;
    let mut numbered_count = 0usize;
    let mut cross_refs = 0usize;
    let mut bookmarks = HashSet::new();
    let mut ref_targets = Vec::new();

    for i in 0..zip.len() {
        let mut item = zip.by_index(i).map_err(|e| e.to_string())?;
        let name = item.name().to_string();
        if !name.ends_with(".xml") {
            continue;
        }
        let mut xml = String::new();
        if item.read_to_string(&mut xml).is_err() {
            continue;
        }
        legacy_ole += RE_OLE_EQ.find_iter(&xml).count();

        if is_word && name == "word/document.xml" {
            for c in RE_BM_NAME.captures_iter(&xml) {
                bookmarks.insert(c[1].to_string());
            }
            for c in RE_REF_FLD.captures_iter(&xml) {
                cross_refs += 1;
                ref_targets.push(c[1].to_string());
            }
            for c in RE_SEQ_EQ.captures_iter(&xml) {
                let instr = c.get(1).or_else(|| c.get(2)).map(|m| m.as_str()).unwrap_or("");
                if !instr.contains("\\h") {
                    numbered_count += 1;
                }
            }
        }

        let is_target_part = if is_word {
            name == "word/document.xml" || name.starts_with("word/header") || name.starts_with("word/footer")
        } else {
            name.starts_with("ppt/slides/slide")
        };
        if !is_target_part {
            continue;
        }

        for (idx, m) in RE_OMATH.find_iter(&xml).enumerate() {
            let chunk = m.as_str();
            let detected_font = if is_word {
                RE_W_FONT
                    .captures_iter(chunk)
                    .map(|c| c[1].to_string())
                    .find(|f| f != "Symbol" && f != "MT Extra")
                    .unwrap_or_else(|| "Cambria Math".into())
            } else {
                RE_A_FONT
                    .captures_iter(chunk)
                    .map(|c| c[1].to_string())
                    .find(|f| f != "Symbol" && f != "MT Extra")
                    .unwrap_or_else(|| "Cambria Math".into())
            };
            *font_dist.entry(detected_font.clone()).or_insert(0) += 1;

            let detected_size = if is_word {
                RE_W_SZ
                    .captures(chunk)
                    .and_then(|c| c[1].parse::<f64>().ok())
                    .map(|hp| hp / 2.0)
            } else {
                RE_A_SZ
                    .captures(chunk)
                    .and_then(|c| c[1].parse::<f64>().ok())
                    .map(|h| h / 100.0)
            };
            let sz_key = detected_size
                .map(|s| format!("{s:.1}pt").replace(".0pt", "pt"))
                .unwrap_or_else(|| "默认".into());
            *size_dist.entry(sz_key).or_insert(0) += 1;

            if let Some(tf) = target_font {
                if !detected_font.eq_ignore_ascii_case(tf) {
                    issues.push(DiagnosticIssue {
                        code: "FONT_MISMATCH".into(),
                        severity: "warning".into(),
                        message: format!("公式 #{} 字体为「{}」，与目标「{}」不一致。", idx + 1, detected_font, tf),
                        auto_fixable: true,
                    });
                }
            }
            if let (Some(ts), Some(ds)) = (target_size, detected_size) {
                if (ds - ts).abs() > 0.1 {
                    issues.push(DiagnosticIssue {
                        code: "SIZE_MISMATCH".into(),
                        severity: "warning".into(),
                        message: format!("公式 #{} 字号为 {}pt，与目标 {}pt 不一致。", idx + 1, ds, ts),
                        auto_fixable: true,
                    });
                }
            }
        }
    }

    if legacy_ole > 0 {
        issues.push(DiagnosticIssue {
            code: "LEGACY_OLE_EQUATION".into(),
            severity: "warning".into(),
            message: format!("检测到 {legacy_ole} 处旧版 MathType / OLE 公式对象，建议转换为原生 Office Math。"),
            auto_fixable: false,
        });
    }

    for target in ref_targets {
        if !bookmarks.contains(&target) {
            issues.push(DiagnosticIssue {
                code: "BROKEN_CROSS_REFERENCE".into(),
                severity: "error".into(),
                message: format!("交叉引用指向的书签「{target}」不存在。"),
                auto_fixable: false,
            });
        }
    }

    let errors = issues.iter().filter(|i| i.severity == "error").count();
    let warnings = issues.iter().filter(|i| i.severity == "warning").count();
    let info = issues.iter().filter(|i| i.severity == "info").count();
    let auto_fixable = issues.iter().filter(|i| i.auto_fixable).count();

    Ok(DiagnoseReport {
        ok: true,
        file: path.display().to_string(),
        host: if is_word { "word".into() } else { "powerpoint".into() },
        summary: DiagnosticSummary {
            native_equations: equations.len(),
            legacy_ole_equations: legacy_ole,
            image_equation_hints: 0,
            numbered_equations: numbered_count,
            cross_references: cross_refs,
            errors,
            warnings,
            info,
            auto_fixable,
            font_distribution: font_dist,
            size_distribution: size_dist,
        },
        issues,
        equations,
    })
}

pub fn repair_file(
    source: &Path,
    output: &Path,
    font: Option<&str>,
    font_size: Option<f64>,
    refresh_numbers: bool,
) -> Result<usize, String> {
    let ext = source
        .extension()
        .and_then(|s| s.to_str())
        .map(|s| s.to_ascii_lowercase())
        .unwrap_or_default();
    match ext.as_str() {
        "docx" => {
            let count = format_all_word(source, output, font, font_size)?;
            if refresh_numbers {
                let _ = refresh_word_numbers(output, output);
            }
            Ok(count)
        }
        "pptx" => format_all_pptx(source, output, font, font_size),
        _ => Err("仅支持修复 .docx 或 .pptx 文档。".into()),
    }
}
