//! Formula OCR: OpenAI-compatible Vision API & Windows native MathInputControl Ink panel.
use base64::{engine::general_purpose::STANDARD, Engine as _};
use serde::Serialize;

#[derive(Debug, Clone, Serialize)]
pub struct OcrStatus {
    pub local_available: bool,
    pub ink_available: bool,
    pub vision_configured: bool,
    pub default_engine: String,
    pub message: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct OcrResult {
    pub latex: String,
    pub engine: String,
}

pub fn ocr_status() -> OcrStatus {
    let vision_configured = !std::env::var("OPENAI_API_KEY").unwrap_or_default().trim().is_empty()
        || !std::env::var("FORMULA_VISION_API_KEY").unwrap_or_default().trim().is_empty();
    let ink_available = cfg!(windows);
    OcrStatus {
        local_available: false,
        ink_available,
        vision_configured,
        default_engine: if vision_configured { "vision".into() } else { "ink".into() },
        message: "支持 Windows 原生数学手写面板（Ink）与 OpenAI 兼容视觉大模型识图。".into(),
    }
}

pub fn clean_ocr_latex(raw: &str) -> String {
    let mut s = raw.trim().to_string();
    if let Some(rest) = s.strip_prefix("```") {
        if let Some((_, body)) = rest.split_once('\n') {
            s = body.trim().to_string();
        }
        if let Some(stripped) = s.strip_suffix("```") {
            s = stripped.trim().to_string();
        }
    }
    for (open, close) in [("$$", "$$"), ("\\[", "\\]"), ("\\(", "\\)"), ("$", "$")] {
        if s.starts_with(open) && s.ends_with(close) && s.len() > open.len() + close.len() {
            s = s[open.len()..s.len() - close.len()].trim().to_string();
        }
    }
    s
}

pub fn recognize_image(
    image_bytes: &[u8],
    is_handwriting: bool,
    api_url: Option<&str>,
    api_key: Option<&str>,
    model: Option<&str>,
) -> Result<OcrResult, String> {
    let key = api_key
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .map(String::from)
        .or_else(|| std::env::var("FORMULA_VISION_API_KEY").ok().filter(|s| !s.trim().is_empty()))
        .or_else(|| std::env::var("OPENAI_API_KEY").ok().filter(|s| !s.trim().is_empty()))
        .ok_or_else(|| {
            "请先配置视觉模型 API Key（或在手写模式下使用 Windows 原生手写面板）。".to_string()
        })?;

    let base_url = api_url
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .map(String::from)
        .or_else(|| std::env::var("FORMULA_VISION_API_URL").ok().filter(|s| !s.trim().is_empty()))
        .unwrap_or_else(|| "https://api.openai.com/v1/chat/completions".to_string());

    let model_name = model
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .map(String::from)
        .or_else(|| std::env::var("FORMULA_VISION_MODEL").ok().filter(|s| !s.trim().is_empty()))
        .unwrap_or_else(|| "gpt-4o-mini".to_string());

    let b64 = STANDARD.encode(image_bytes);
    let prompt = if is_handwriting {
        "Transcribe this handwritten mathematical or chemical formula into clean LaTeX only. Output ONLY the raw LaTeX expression without $ or explanations."
    } else {
        "Transcribe the mathematical or chemical formula in this image into clean LaTeX only. Output ONLY the raw LaTeX expression without $ or explanations."
    };

    let body = serde_json::json!({
        "model": model_name,
        "messages": [{
            "role": "user",
            "content": [
                { "type": "text", "text": prompt },
                { "type": "image_url", "image_url": { "url": format!("data:image/png;base64,{b64}") } }
            ]
        }],
        "max_tokens": 512,
        "temperature": 0.0
    });

    let resp = ureq::post(&base_url)
        .set("Authorization", &format!("Bearer {key}"))
        .set("Content-Type", "application/json")
        .send_json(body)
        .map_err(|e| format!("视觉识别请求失败：{e}"))?;

    let json: serde_json::Value = resp.into_json().map_err(|e| format!("解析识别结果失败：{e}"))?;
    let content = json
        .pointer("/choices/0/message/content")
        .and_then(|v| v.as_str())
        .unwrap_or("");
    let latex = clean_ocr_latex(content);
    if latex.is_empty() {
        return Err("未能识别出有效公式，请尝试更清晰的图片。".into());
    }
    Ok(OcrResult { latex, engine: format!("vision:{model_name}") })
}

/// Launch Windows built-in Math Input Panel (`mip.exe`) or return helpful hint.
pub fn open_windows_math_input() -> Result<OcrResult, String> {
    #[cfg(windows)]
    {
        let mip = std::path::Path::new(r"C:\Program Files\Common Files\microsoft shared\Ink\mip.exe");
        if mip.is_file() {
            std::process::Command::new(mip)
                .spawn()
                .map_err(|e| format!("无法启动 Windows 数学输入面板：{e}"))?;
            return Err("已打开 Windows 数学输入面板，请在面板中书写后复制公式或使用画板识图。".into());
        }
    }
    Err("当前系统未启用 Windows 数学输入面板，请使用手写画板或粘贴截图配合视觉 API 识别。".into())
}
