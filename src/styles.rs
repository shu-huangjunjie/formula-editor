//! Typography, installed Windows font enumeration, and SQLite style template storage.
use once_cell::sync::Lazy;
use rusqlite::{params, Connection};
use serde::{Deserialize, Serialize};
use std::collections::BTreeSet;
use std::path::{Path, PathBuf};

const DEFAULT_STYLE_JSON: &str = include_str!("../assets/default_style.json");

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq)]
pub struct EquationStyle {
    pub font: Option<String>,
    #[serde(rename = "fontSize")]
    pub font_size: Option<f64>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct StyleTemplate {
    pub name: String,
    pub font: Option<String>,
    #[serde(rename = "fontSize")]
    pub font_size: Option<f64>,
}

static DEFAULT_STYLE: Lazy<EquationStyle> = Lazy::new(|| {
    serde_json::from_str(DEFAULT_STYLE_JSON).unwrap_or(EquationStyle {
        font: Some("Times New Roman".into()),
        font_size: Some(12.0),
    })
});

pub fn default_style() -> EquationStyle {
    DEFAULT_STYLE.clone()
}

pub fn read_style(font: Option<&str>, font_size: Option<&str>, new_equation: bool) -> Result<EquationStyle, String> {
    let def = if new_equation {
        default_style()
    } else {
        EquationStyle { font: None, font_size: None }
    };
    let clean_font = match font {
        Some(raw) => {
            let t = raw.trim();
            if t.is_empty() {
                None
            } else if t.len() > 128 || t.chars().any(|c| c.is_control()) {
                return Err("请输入有效的字体名称。".into());
            } else {
                Some(t.to_string())
            }
        }
        None => def.font,
    };
    let clean_size = match font_size {
        Some(raw) => {
            let t = raw.trim();
            if t.is_empty() {
                None
            } else {
                let sz: f64 = t.parse().map_err(|_| "字号需要填写数字。".to_string())?;
                if !sz.is_finite() || !(1.0..=1638.0).contains(&sz) || (sz * 2.0).fract() != 0.0 {
                    return Err("字号须为 1 到 1638 磅，最小步长为 0.5 磅。".into());
                }
                Some(sz)
            }
        }
        None => def.font_size,
    };
    Ok(EquationStyle { font: clean_font, font_size: clean_size })
}

pub fn app_data_dir() -> PathBuf {
    let base = dirs::data_local_dir().unwrap_or_else(|| PathBuf::from("."));
    let dir = base.join("Formula Editor");
    let _ = std::fs::create_dir_all(&dir);
    dir
}

pub fn style_database_path() -> PathBuf {
    app_data_dir().join("styles.sqlite3")
}

fn open_db(path: &Path) -> Result<Connection, String> {
    if let Some(parent) = path.parent() {
        let _ = std::fs::create_dir_all(parent);
    }
    let conn = Connection::open(path).map_err(|e| format!("无法打开样式数据库：{e}"))?;
    conn.execute(
        "CREATE TABLE IF NOT EXISTS templates (name TEXT PRIMARY KEY COLLATE NOCASE, font TEXT, font_size REAL)",
        [],
    )
    .map_err(|e| format!("初始化样式表失败：{e}"))?;
    Ok(conn)
}

pub fn list_templates(path: &Path) -> Result<Vec<StyleTemplate>, String> {
    let conn = open_db(path)?;
    let mut stmt = conn
        .prepare("SELECT name, font, font_size FROM templates ORDER BY name")
        .map_err(|e| e.to_string())?;
    let rows = stmt
        .query_map([], |row| {
            Ok(StyleTemplate {
                name: row.get(0)?,
                font: row.get(1)?,
                font_size: row.get(2)?,
            })
        })
        .map_err(|e| e.to_string())?;
    let mut out = Vec::new();
    for r in rows {
        out.push(r.map_err(|e| e.to_string())?);
    }
    Ok(out)
}

pub fn save_template(path: &Path, name: &str, style: &EquationStyle) -> Result<StyleTemplate, (u16, String)> {
    let trimmed = name.trim();
    if trimmed.is_empty() || trimmed.chars().count() > 64 || trimmed.chars().any(|c| c.is_control()) {
        return Err((400, "模板名称须为 1 到 64 个可显示字符。".into()));
    }
    if style.font.is_none() && style.font_size.is_none() {
        return Err((400, "请先选择要保存的字体或字号。".into()));
    }
    let conn = open_db(path).map_err(|e| (500, e))?;
    match conn.execute(
        "INSERT INTO templates (name, font, font_size) VALUES (?1, ?2, ?3)",
        params![trimmed, style.font, style.font_size],
    ) {
        Ok(_) => Ok(StyleTemplate {
            name: trimmed.to_string(),
            font: style.font.clone(),
            font_size: style.font_size,
        }),
        Err(rusqlite::Error::SqliteFailure(err, _))
            if err.code == rusqlite::ErrorCode::ConstraintViolation =>
        {
            Err((409, "已有同名模板，请使用其他名称。".into()))
        }
        Err(e) => Err((500, format!("无法保存样式模板：{e}"))),
    }
}

pub fn delete_template(path: &Path, name: &str) -> Result<String, (u16, String)> {
    let trimmed = name.trim();
    if trimmed.is_empty() {
        return Err((400, "请指定要删除的模板名称。".into()));
    }
    if !path.exists() {
        return Err((404, "未找到指定名称的模板。".into()));
    }
    let conn = open_db(path).map_err(|e| (500, e))?;
    let affected = conn
        .execute("DELETE FROM templates WHERE name = ?1", params![trimmed])
        .map_err(|e| (500, format!("删除模板失败：{e}")))?;
    if affected == 0 {
        return Err((404, "未找到指定名称的模板。".into()));
    }
    Ok(trimmed.to_string())
}

static INSTALLED_FONTS: Lazy<Vec<String>> = Lazy::new(enumerate_installed_fonts);

pub fn installed_fonts() -> &'static [String] {
    &INSTALLED_FONTS
}

#[cfg(windows)]
fn enumerate_installed_fonts() -> Vec<String> {
    use windows_sys::Win32::Graphics::Gdi::{
        CreateCompatibleDC, DeleteDC, EnumFontFamiliesExW, DEFAULT_CHARSET, LOGFONTW, TEXTMETRICW,
    };

    unsafe extern "system" fn callback(
        lpelfe: *const LOGFONTW,
        _lpntme: *const TEXTMETRICW,
        _font_type: u32,
        lparam: isize,
    ) -> i32 {
        if lpelfe.is_null() || lparam == 0 {
            return 1;
        }
        let face = &(*lpelfe).lfFaceName;
        let len = face.iter().position(|&c| c == 0).unwrap_or(face.len());
        let name = String::from_utf16_lossy(&face[..len]);
        if !name.is_empty() && !name.starts_with('@') {
            let set = &mut *(lparam as *mut BTreeSet<String>);
            set.insert(name);
        }
        1
    }

    let mut set: BTreeSet<String> = BTreeSet::new();
    unsafe {
        let dc = CreateCompatibleDC(std::ptr::null_mut());
        if !dc.is_null() {
            let mut lf: LOGFONTW = std::mem::zeroed();
            lf.lfCharSet = DEFAULT_CHARSET as u8;
            EnumFontFamiliesExW(dc, &mut lf, Some(callback), &mut set as *mut _ as isize, 0);
            DeleteDC(dc);
        }
    }
    let preferred = ["Cambria Math", "Times New Roman", "Arial"];
    let mut out = Vec::with_capacity(set.len());
    for p in preferred {
        if set.remove(p) {
            out.push(p.to_string());
        }
    }
    let mut rest: Vec<String> = set.into_iter().collect();
    rest.sort_by_key(|a| a.to_lowercase());
    out.extend(rest);
    if out.is_empty() {
        return vec!["Cambria Math".into(), "Times New Roman".into(), "Arial".into()];
    }
    out
}

#[cfg(not(windows))]
fn enumerate_installed_fonts() -> Vec<String> {
    vec!["Cambria Math".into(), "Times New Roman".into(), "Arial".into()]
}
