//! Multi-threaded local HTTP server serving the embedded React+MathLive Web UI and all `/api/*` routes.
use crate::chemistry::{chem_to_latex, expand_chemistry};
use crate::diagnose::{diagnose_file, repair_file};
use crate::docx_ops::{
    edit_word_equation, insert_word_equation_bytes, read_word_selection_latex, WordInsertOptions,
};
use crate::latex_to_omml::{latex_to_mathml, latex_to_omml};
use crate::ocr::{ocr_status, open_windows_math_input, recognize_image};
use crate::pptx_ops::{insert_pptx_equation_bytes, read_pptx_selection_latex};
use crate::styles::{
    delete_template, installed_fonts, list_templates, read_style, save_template, style_database_path,
    EquationStyle,
};
use crate::updater::{apply_update, check_update, get_update_repo, save_update_repo, APP_VERSION};
use base64::{engine::general_purpose::STANDARD, Engine as _};
use rand::RngCore;
use rust_embed::RustEmbed;
use serde::Serialize;
use std::collections::HashMap;
use std::io::Cursor;
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex};
use tiny_http::{Header, Method, Request, Response, Server, StatusCode};

#[derive(RustEmbed)]
#[folder = "assets/static/"]
pub struct StaticAssets;

#[derive(Debug, Clone)]
pub struct RibbonSession {
    pub session_id: String,
    pub folder: PathBuf,
    pub host: String,
    pub mode: String,
    pub layout: String,
    pub owner: isize,
    pub initial: String,
    pub initial_style: EquationStyle,
    pub preserve_font: Option<String>,
    pub finished: bool,
}

#[derive(Debug, Clone, Serialize)]
pub struct RibbonSessionPayload {
    pub idle: bool,
    #[serde(rename = "sessionId")]
    pub session_id: String,
    pub host: String,
    pub mode: String,
    pub layout: String,
    pub latex: String,
    pub font: Option<String>,
    #[serde(rename = "fontSize")]
    pub font_size: Option<f64>,
}

impl RibbonSession {
    pub fn to_payload(&self) -> RibbonSessionPayload {
        RibbonSessionPayload {
            idle: false,
            session_id: self.session_id.clone(),
            host: self.host.clone(),
            mode: self.mode.clone(),
            layout: self.layout.clone(),
            latex: self.initial.clone(),
            font: self.initial_style.font.clone(),
            font_size: self.initial_style.font_size,
        }
    }
}

pub fn idle_payload() -> RibbonSessionPayload {
    let def = crate::styles::default_style();
    RibbonSessionPayload {
        idle: true,
        session_id: String::new(),
        host: "word".into(),
        mode: "insert".into(),
        layout: String::new(),
        latex: String::new(),
        font: def.font,
        font_size: def.font_size,
    }
}

pub fn prepare_ribbon_session(
    folder: &Path,
    host: &str,
    mode: &str,
    layout: &str,
    owner: isize,
) -> Result<RibbonSession, String> {
    let initial = if mode == "edit" {
        if host == "word" {
            read_word_selection_latex(&folder.join("selection.xml"))?
        } else {
            read_pptx_selection_latex(folder)?
        }
    } else {
        String::new()
    };

    let ctx_path = folder.join("context.json");
    let mut ctx_font: Option<String> = None;
    let mut ctx_size: Option<String> = None;
    let mut ctx_layout = String::new();
    let mut preserve_font: Option<String> = None;
    if ctx_path.is_file() {
        if let Ok(raw) = std::fs::read_to_string(&ctx_path) {
            let clean = raw.trim_start_matches('\u{feff}');
            if let Ok(v) = serde_json::from_str::<serde_json::Value>(clean) {
                ctx_font = v.get("font").and_then(|x| x.as_str()).map(String::from);
                if let Some(sz) = v.get("fontSize") {
                    if let Some(f) = sz.as_f64() {
                        ctx_size = Some(f.to_string());
                    } else if let Some(s) = sz.as_str() {
                        ctx_size = Some(s.to_string());
                    }
                }
                ctx_layout = v.get("layout").and_then(|x| x.as_str()).unwrap_or("").to_string();
                preserve_font = v.get("preserveFont").and_then(|x| x.as_str()).map(String::from);
            }
        }
    }
    let initial_style = read_style(ctx_font.as_deref(), ctx_size.as_deref(), mode == "insert")?;
    let mut bytes = [0u8; 8];
    rand::thread_rng().fill_bytes(&mut bytes);
    let session_id = hex::encode(bytes);
    let effective_layout = if !layout.is_empty() { layout.to_string() } else { ctx_layout };

    Ok(RibbonSession {
        session_id,
        folder: folder.to_path_buf(),
        host: host.to_string(),
        mode: mode.to_string(),
        layout: effective_layout,
        owner,
        initial,
        initial_style,
        preserve_font,
        finished: false,
    })
}

pub fn write_atomic_json(path: &Path, val: &serde_json::Value) -> Result<(), String> {
    let tmp = path.with_extension(format!("tmp.{}", std::process::id()));
    std::fs::write(&tmp, serde_json::to_string(val).unwrap()).map_err(|e| e.to_string())?;
    std::fs::rename(&tmp, path)
        .or_else(|_| std::fs::copy(&tmp, path).and_then(|_| std::fs::remove_file(&tmp)))
        .map_err(|e| e.to_string())
}

pub fn commit_ribbon_session(
    session: &RibbonSession,
    action: &str,
    fields: &HashMap<String, String>,
) -> Result<(), String> {
    if action == "apply" {
        let latex = fields.get("latex").map(String::as_str).unwrap_or("");
        let font_in = fields.get("font").map(String::as_str);
        let size_in = fields.get("fontSize").map(String::as_str);
        let style = read_style(
            font_in.or(session.initial_style.font.as_deref()),
            size_in,
            false,
        )?;
        let effective_size = style.font_size.or(session.initial_style.font_size);
        let replace = session.mode != "edit" || latex != session.initial;
        if replace {
            let omml = latex_to_omml(latex)?;
            let font = style
                .font
                .clone()
                .or_else(|| if session.mode == "edit" { session.initial_style.font.clone().or(session.preserve_font.clone()) } else { None });
            if session.host == "word" {
                let out = session.folder.join("result.docx");
                let opts = WordInsertOptions {
                    layout: "inline".into(),
                    font,
                    font_size: effective_size,
                    ..Default::default()
                };
                crate::docx_ops::insert_word_equation(None, &out, &omml, &opts)?;
            } else {
                let out = session.folder.join("result.pptx");
                crate::pptx_ops::insert_pptx_equation(None, &out, &omml, 1, 0.5, 0.5, font.as_deref(), effective_size)?;
            }
        }
        let decision = serde_json::json!({
            "font": style.font,
            "fontSize": effective_size,
            "replace": replace,
        });
        write_atomic_json(&session.folder.join("apply.json"), &decision)?;
    }
    write_atomic_json(&session.folder.join("done.json"), &serde_json::json!({ "action": action }))
}

pub struct DaemonCallbacks {
    pub token: String,
    pub desktop_key: String,
    pub fingerprint: String,
    pub on_open: Box<dyn Fn(&RibbonSession, &RibbonSessionPayload) -> Result<(), String> + Send + Sync>,
    pub on_finish: Box<dyn Fn(&RibbonSession, &str) + Send + Sync>,
    pub on_shutdown: Box<dyn Fn() + Send + Sync>,
    pub is_ready: Box<dyn Fn() -> bool + Send + Sync>,
    pub is_visible: Box<dyn Fn() -> bool + Send + Sync>,
}

pub struct ServerState {
    pub db_path: PathBuf,
    pub session: Mutex<Option<RibbonSession>>,
    pub daemon: Option<DaemonCallbacks>,
}

impl ServerState {
    pub fn standalone() -> Self {
        Self {
            db_path: style_database_path(),
            session: Mutex::new(None),
            daemon: None,
        }
    }

    pub fn cancel_active_session(&self) -> Option<RibbonSession> {
        let mut guard = self.session.lock().unwrap();
        let sess = guard.take()?;
        if sess.finished {
            return None;
        }
        let _ = write_atomic_json(&sess.folder.join("done.json"), &serde_json::json!({ "action": "cancel" }));
        Some(sess)
    }

    pub fn has_active_session(&self) -> bool {
        let guard = self.session.lock().unwrap();
        guard.as_ref().map(|s| !s.finished).unwrap_or(false)
    }
}

fn json_resp(status: u16, val: serde_json::Value) -> Response<Cursor<Vec<u8>>> {
    let body = serde_json::to_vec(&val).unwrap_or_else(|_| b"{}".to_vec());
    let mut r = Response::from_data(body).with_status_code(StatusCode(status));
    r.add_header(Header::from_bytes("Content-Type", "application/json; charset=utf-8").unwrap());
    r
}

fn bytes_resp(status: u16, data: Vec<u8>, content_type: &str, filename: Option<&str>) -> Response<Cursor<Vec<u8>>> {
    let mut r = Response::from_data(data).with_status_code(StatusCode(status));
    r.add_header(Header::from_bytes("Content-Type", content_type).unwrap());
    if let Some(name) = filename {
        let encoded = urlencoding::encode(name);
        r.add_header(
            Header::from_bytes(
                "Content-Disposition",
                format!("attachment; filename=\"{name}\"; filename*=UTF-8''{encoded}"),
            )
            .unwrap(),
        );
    }
    r
}

fn mime_for(path: &str) -> &'static str {
    match Path::new(path).extension().and_then(|s| s.to_str()).unwrap_or("") {
        "html" => "text/html; charset=utf-8",
        "js" | "mjs" => "application/javascript; charset=utf-8",
        "css" => "text/css; charset=utf-8",
        "svg" => "image/svg+xml",
        "ico" => "image/x-icon",
        "png" => "image/png",
        "woff2" => "font/woff2",
        "woff" => "font/woff",
        "ttf" => "font/ttf",
        "wav" => "audio/wav",
        "json" => "application/json",
        _ => "application/octet-stream",
    }
}

struct ParsedForm {
    fields: HashMap<String, String>,
    files: Vec<(String, String, Vec<u8>)>, // (field_name, filename, bytes)
}

fn parse_request_body(req: &mut Request) -> ParsedForm {
    let ct = req
        .headers()
        .iter()
        .find(|h| h.field.equiv("Content-Type"))
        .map(|h| h.value.as_str().to_string())
        .unwrap_or_default();

    let mut raw = Vec::new();
    let _ = req.as_reader().read_to_end(&mut raw);
    let mut fields = HashMap::new();
    let mut files = Vec::new();

    if ct.contains("multipart/form-data") {
        if let Some(boundary) = ct
            .split(';')
            .find_map(|p| p.trim().strip_prefix("boundary="))
            .map(|b| b.trim_matches('"'))
        {
            let delim = format!("--{boundary}").into_bytes();
            let mut pos = 0usize;
            while let Some(rel) = find_subslice(&raw[pos..], &delim) {
                let start = pos + rel + delim.len();
                if raw[start..].starts_with(b"--") {
                    break;
                }
                let part_start = if raw[start..].starts_with(b"\r\n") { start + 2 } else { start };
                let Some(next_rel) = find_subslice(&raw[part_start..], &delim) else { break };
                let mut part = &raw[part_start..part_start + next_rel];
                if part.ends_with(b"\r\n") {
                    part = &part[..part.len() - 2];
                }
                if let Some(hdr_end) = find_subslice(part, b"\r\n\r\n") {
                    let hdr_str = String::from_utf8_lossy(&part[..hdr_end]);
                    let body = &part[hdr_end + 4..];
                    let mut field_name = String::new();
                    let mut filename: Option<String> = None;
                    for line in hdr_str.lines() {
                        if line.to_ascii_lowercase().starts_with("content-disposition:") {
                            for seg in line.split(';') {
                                let t = seg.trim();
                                if let Some(v) = t.strip_prefix("name=") {
                                    field_name = v.trim_matches('"').to_string();
                                } else if let Some(v) = t.strip_prefix("filename=") {
                                    filename = Some(v.trim_matches('"').to_string());
                                }
                            }
                        }
                    }
                    if let Some(fname) = filename {
                        if !fname.is_empty() {
                            files.push((field_name, fname, body.to_vec()));
                        }
                    } else if !field_name.is_empty() {
                        fields.insert(field_name, String::from_utf8_lossy(body).to_string());
                    }
                }
                pos = part_start + next_rel;
            }
        }
    } else if ct.contains("application/json") {
        if let Ok(serde_json::Value::Object(map)) = serde_json::from_slice::<serde_json::Value>(&raw) {
            for (k, v) in map {
                let s = match v {
                    serde_json::Value::String(s) => s,
                    other => other.to_string(),
                };
                fields.insert(k, s);
            }
        }
    } else {
        // application/x-www-form-urlencoded
        let text = String::from_utf8_lossy(&raw);
        for pair in text.split('&') {
            if let Some((k, v)) = pair.split_once('=') {
                let dk = urlencoding::decode(&k.replace('+', " ")).unwrap_or_default().into_owned();
                let dv = urlencoding::decode(&v.replace('+', " ")).unwrap_or_default().into_owned();
                fields.insert(dk, dv);
            }
        }
    }

    ParsedForm { fields, files }
}

fn find_subslice(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    haystack.windows(needle.len()).position(|w| w == needle)
}

fn header_val(req: &Request, name: &str) -> Option<String> {
    req.headers()
        .iter()
        .find(|h| h.field.as_str().as_str().eq_ignore_ascii_case(name))
        .map(|h| h.value.as_str().to_string())
}

fn handle_request(mut req: Request, state: Arc<ServerState>) {
    let url = req.url().to_string();
    let (path, query) = url.split_once('?').unwrap_or((&url, ""));
    let method = req.method().clone();

    // CSRF header check on mutating API calls
    if matches!(method, Method::Post | Method::Delete | Method::Put) {
        if header_val(&req, "X-Formula-Editor").as_deref() != Some("1") {
            let _ = req.respond(json_resp(403, serde_json::json!({ "error": "Forbidden" })));
            return;
        }
    }

    // Daemon endpoints (token protected)
    if path.starts_with("/api/daemon/") {
        let Some(ref daemon) = state.daemon else {
            let _ = req.respond(json_resp(404, serde_json::json!({ "error": "not daemon" })));
            return;
        };
        if header_val(&req, "X-Ribbon-Token").as_deref() != Some(daemon.token.as_str()) {
            let _ = req.respond(json_resp(403, serde_json::json!({ "error": "unauthorized" })));
            return;
        }
        match (method, path) {
            (Method::Get, "/api/daemon/ping") => {
                let resp = serde_json::json!({
                    "ok": true,
                    "pid": std::process::id(),
                    "version": APP_VERSION,
                    "fingerprint": daemon.fingerprint,
                    "desktop": daemon.desktop_key,
                    "ready": (daemon.is_ready)(),
                    "busy": state.has_active_session(),
                    "visible": (daemon.is_visible)(),
                });
                let _ = req.respond(json_resp(200, resp));
            }
            (Method::Post, "/api/daemon/open") => {
                let form = parse_request_body(&mut req);
                let folder = form.fields.get("folder").cloned().unwrap_or_default();
                let host = form.fields.get("host").cloned().unwrap_or_default();
                let mode = form.fields.get("mode").cloned().unwrap_or_default();
                let layout = form.fields.get("layout").cloned().unwrap_or_default();
                let owner: isize = form.fields.get("owner").and_then(|s| s.parse().ok()).unwrap_or(0);
                if folder.is_empty() || !matches!(host.as_str(), "word" | "powerpoint") || !matches!(mode.as_str(), "insert" | "edit") {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": "invalid session arguments" })));
                    return;
                }
                match prepare_ribbon_session(Path::new(&folder), &host, &mode, &layout, owner) {
                    Ok(sess) => {
                        let payload = sess.to_payload();
                        let sid = sess.session_id.clone();
                        {
                            let mut guard = state.session.lock().unwrap();
                            if let Some(prev) = guard.take() {
                                if !prev.finished {
                                    let _ = write_atomic_json(&prev.folder.join("done.json"), &serde_json::json!({ "action": "cancel" }));
                                }
                            }
                            *guard = Some(sess.clone());
                        }
                        match (daemon.on_open)(&sess, &payload) {
                            Ok(()) => {
                                let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true, "pid": std::process::id(), "sessionId": sid })));
                            }
                            Err(e) => {
                                *state.session.lock().unwrap() = None;
                                let _ = req.respond(json_resp(500, serde_json::json!({ "ok": false, "error": e })));
                            }
                        }
                    }
                    Err(e) => {
                        let _ = std::fs::write(Path::new(&folder).join("error.txt"), &e);
                        let _ = write_atomic_json(&Path::new(&folder).join("done.json"), &serde_json::json!({ "action": "error" }));
                        let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                    }
                }
            }
            (Method::Post, "/api/daemon/shutdown") => {
                let form = parse_request_body(&mut req);
                let force = form.fields.get("force").map(|s| s == "true" || s == "1").unwrap_or(false);
                if state.has_active_session() && !force {
                    let _ = req.respond(json_resp(409, serde_json::json!({ "ok": false, "busy": true, "error": "编辑器当前正在使用中。" })));
                    return;
                }
                let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true })));
                (daemon.on_shutdown)();
            }
            _ => {
                let _ = req.respond(json_resp(404, serde_json::json!({ "error": "not found" })));
            }
        }
        return;
    }

    // Core API routes
    match (method.clone(), path) {
        (Method::Get, "/api/ribbon") => {
            let guard = state.session.lock().unwrap();
            let payload = guard.as_ref().map(RibbonSession::to_payload).unwrap_or_else(idle_payload);
            let _ = req.respond(json_resp(200, serde_json::to_value(payload).unwrap()));
        }
        (Method::Post, "/api/ribbon") => {
            let form = parse_request_body(&mut req);
            let action = form.fields.get("action").map(String::as_str).unwrap_or("");
            if !matches!(action, "apply" | "cancel") {
                let _ = req.respond(json_resp(400, serde_json::json!({ "error": "未知操作。" })));
                return;
            }
            let sess = {
                let guard = state.session.lock().unwrap();
                match guard.as_ref() {
                    Some(s) if !s.finished => s.clone(),
                    _ => {
                        let _ = req.respond(json_resp(409, serde_json::json!({ "error": "当前没有活动的编辑会话。" })));
                        return;
                    }
                }
            };
            if let Some(req_sid) = form.fields.get("sessionId") {
                if !req_sid.is_empty() && req_sid != &sess.session_id {
                    let _ = req.respond(json_resp(409, serde_json::json!({ "error": "会话已更新，请重试。" })));
                    return;
                }
            }
            if let Err(e) = commit_ribbon_session(&sess, action, &form.fields) {
                let _ = req.respond(json_resp(400, serde_json::json!({ "error": e })));
                return;
            }
            *state.session.lock().unwrap() = None;
            let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true })));
            if let Some(ref daemon) = state.daemon {
                (daemon.on_finish)(&sess, action);
            }
        }
        (Method::Get, "/api/styles") => {
            match list_templates(&state.db_path) {
                Ok(tpls) => {
                    let _ = req.respond(json_resp(200, serde_json::json!({
                        "fonts": installed_fonts(),
                        "templates": tpls,
                    })));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(500, serde_json::json!({ "error": e })));
                }
            }
        }
        (Method::Post, "/api/styles") => {
            let form = parse_request_body(&mut req);
            let name = form.fields.get("name").map(String::as_str).unwrap_or("");
            match read_style(
                form.fields.get("font").map(String::as_str),
                form.fields.get("fontSize").map(String::as_str),
                false,
            ) {
                Ok(style) => match save_template(&state.db_path, name, &style) {
                    Ok(saved) => {
                        let _ = req.respond(json_resp(201, serde_json::json!({ "template": saved })));
                    }
                    Err((code, msg)) => {
                        let _ = req.respond(json_resp(code, serde_json::json!({ "error": msg })));
                    }
                },
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "error": e })));
                }
            }
        }
        (Method::Delete, p) if p.starts_with("/api/styles/") => {
            let raw = &p["/api/styles/".len()..];
            let name = urlencoding::decode(raw).unwrap_or_default().into_owned();
            match delete_template(&state.db_path, &name) {
                Ok(del) => {
                    let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true, "deleted": del })));
                }
                Err((code, msg)) => {
                    let _ = req.respond(json_resp(code, serde_json::json!({ "error": msg })));
                }
            }
        }
        (Method::Post, "/api/mathml") => {
            let form = parse_request_body(&mut req);
            let latex = form.fields.get("latex").map(String::as_str).unwrap_or("");
            match latex_to_mathml(latex) {
                Ok(mml) => {
                    let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true, "mathml": mml })));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Post, "/api/chem/preview") => {
            let form = parse_request_body(&mut req);
            let raw = form.fields.get("chem").map(String::as_str).unwrap_or("").trim();
            if raw.is_empty() {
                let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true, "latex": "", "expanded": "" })));
                return;
            }
            let (latex, expanded_res) = if raw.contains("\\ce{") || raw.contains("\\pu{") {
                (raw.to_string(), expand_chemistry(raw))
            } else {
                (format!("\\ce{{{raw}}}"), chem_to_latex(raw))
            };
            match expanded_res.and_then(|exp| latex_to_omml(&exp).map(|_| exp)) {
                Ok(expanded) => {
                    let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true, "latex": latex, "expanded": expanded })));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Get, "/api/ocr/status") => {
            let mut val = serde_json::to_value(ocr_status()).unwrap();
            val["ok"] = serde_json::Value::Bool(true);
            let _ = req.respond(json_resp(200, val));
        }
        (Method::Post, "/api/ocr") => {
            let form = parse_request_body(&mut req);
            let img_bytes = if let Some((_, _, data)) = form.files.into_iter().find(|(k, _, _)| k == "image") {
                Some(data)
            } else if let Some(data_url) = form.fields.get("imageData") {
                let b64 = data_url.split_once(',').map(|(_, b)| b).unwrap_or(data_url).trim();
                STANDARD.decode(b64).ok()
            } else {
                None
            };
            let Some(bytes) = img_bytes else {
                let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": "请上传公式图片、粘贴截图或在手写画板上绘制公式。" })));
                return;
            };
            let is_hw = matches!(form.fields.get("handwriting").map(String::as_str), Some("1" | "true" | "yes"));
            match recognize_image(
                &bytes,
                is_hw,
                form.fields.get("apiUrl").map(String::as_str),
                form.fields.get("apiKey").map(String::as_str),
                form.fields.get("model").map(String::as_str),
            ) {
                Ok(res) => {
                    let mut val = serde_json::to_value(res).unwrap();
                    val["ok"] = serde_json::Value::Bool(true);
                    let _ = req.respond(json_resp(200, val));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Post, "/api/ocr/ink") => match open_windows_math_input() {
            Ok(res) => {
                let mut val = serde_json::to_value(res).unwrap();
                val["ok"] = serde_json::Value::Bool(true);
                let _ = req.respond(json_resp(200, val));
            }
            Err(e) => {
                let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
            }
        },
        (Method::Get, "/api/update/info") => {
            let repo = get_update_repo(None).unwrap_or_else(|_| crate::updater::DEFAULT_GITHUB_REPO.into());
            let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true, "version": APP_VERSION, "repo": repo })));
        }
        (Method::Get, "/api/update/check") => {
            let repo = query.split('&').find_map(|p| p.strip_prefix("repo=")).map(|v| urlencoding::decode(v).unwrap_or_default().into_owned());
            match check_update(repo.as_deref()) {
                Ok(res) => {
                    let mut val = serde_json::to_value(res).unwrap();
                    val["ok"] = serde_json::Value::Bool(true);
                    let _ = req.respond(json_resp(200, val));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Post, "/api/update/config") => {
            let form = parse_request_body(&mut req);
            let repo = form.fields.get("repo").map(String::as_str).unwrap_or("");
            match save_update_repo(repo) {
                Ok(clean) => {
                    let _ = req.respond(json_resp(200, serde_json::json!({ "ok": true, "repo": clean })));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Post, "/api/update/apply") => {
            let form = parse_request_body(&mut req);
            let repo = form.fields.get("repo").map(String::as_str);
            let force = matches!(form.fields.get("force").map(String::as_str), Some("1" | "true"));
            match apply_update(repo, true, force, None) {
                Ok(res) => {
                    let mut val = serde_json::to_value(res).unwrap();
                    val["ok"] = serde_json::Value::Bool(true);
                    let _ = req.respond(json_resp(200, val));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Post, "/api/insert") => {
            let form = parse_request_body(&mut req);
            let host = form.fields.get("host").map(String::as_str).unwrap_or("word");
            let latex = form.fields.get("latex").map(String::as_str).unwrap_or("");
            let style = match read_style(
                form.fields.get("font").map(String::as_str),
                form.fields.get("fontSize").map(String::as_str),
                true,
            ) {
                Ok(s) => s,
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                    return;
                }
            };
            let omml = match latex_to_omml(latex) {
                Ok(o) => o,
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                    return;
                }
            };
            let tmp = tempfile::tempdir().unwrap();
            let uploaded = form.files.into_iter().find(|(k, _, _)| k == "file");
            let (src_path, download_name) = if let Some((_, fname, data)) = uploaded {
                let ext = if host == "word" { ".docx" } else { ".pptx" };
                let p = tmp.path().join(format!("in{ext}"));
                let _ = std::fs::write(&p, data);
                let stem = Path::new(&fname).file_stem().and_then(|s| s.to_str()).unwrap_or("formula");
                (Some(p), format!("{stem}.formula{ext}"))
            } else {
                let ext = if host == "word" { ".docx" } else { ".pptx" };
                (None, format!("formula{ext}"))
            };

            let bytes_res = if host == "word" {
                let opts = WordInsertOptions {
                    paragraph: form.fields.get("paragraph").and_then(|s| s.parse().ok()),
                    layout: form.fields.get("layout").cloned().unwrap_or_else(|| "display".into()),
                    numbered: matches!(form.fields.get("numbered").map(String::as_str), Some("1" | "true" | "yes")),
                    font: style.font,
                    font_size: style.font_size,
                    chapter: form.fields.get("chapter").filter(|s| !s.is_empty()).cloned(),
                    chapter_sep: form.fields.get("chapterSep").cloned().unwrap_or_else(|| ".".into()),
                    label: form.fields.get("label").filter(|s| !s.is_empty()).cloned(),
                };
                insert_word_equation_bytes(src_path.as_deref(), &omml, &opts)
            } else {
                let slide = form.fields.get("slide").and_then(|s| s.parse().ok()).unwrap_or(1);
                let x = form.fields.get("x").and_then(|s| s.parse().ok()).unwrap_or(0.5);
                let y = form.fields.get("y").and_then(|s| s.parse().ok()).unwrap_or(0.5);
                insert_pptx_equation_bytes(src_path.as_deref(), &omml, slide, x, y, style.font.as_deref(), style.font_size)
            };

            match bytes_res {
                Ok(data) => {
                    let _ = req.respond(bytes_resp(200, data, "application/octet-stream", Some(&download_name)));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Post, "/api/inspect") => {
            let form = parse_request_body(&mut req);
            let Some((_, fname, data)) = form.files.into_iter().find(|(k, _, _)| k == "file") else {
                let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": "请选择一个 .docx 或 .pptx 文档。" })));
                return;
            };
            let style = read_style(
                form.fields.get("font").map(String::as_str),
                form.fields.get("fontSize").map(String::as_str),
                true,
            )
            .unwrap_or_else(|_| crate::styles::default_style());
            let tmp = tempfile::tempdir().unwrap();
            let ext = Path::new(&fname).extension().and_then(|s| s.to_str()).unwrap_or("docx");
            let src = tmp.path().join(format!("input.{ext}"));
            let _ = std::fs::write(&src, data);
            match diagnose_file(&src, style.font.as_deref(), style.font_size) {
                Ok(mut rep) => {
                    rep.file = fname;
                    let _ = req.respond(json_resp(200, serde_json::to_value(rep).unwrap()));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Post, "/api/repair") => {
            let form = parse_request_body(&mut req);
            let Some((_, fname, data)) = form.files.into_iter().find(|(k, _, _)| k == "file") else {
                let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": "请选择一个 .docx 或 .pptx 文档。" })));
                return;
            };
            let style = read_style(
                form.fields.get("font").map(String::as_str),
                form.fields.get("fontSize").map(String::as_str),
                true,
            )
            .unwrap_or_else(|_| crate::styles::default_style());
            let refresh = !matches!(form.fields.get("refreshNumbers").map(String::as_str), Some("0" | "false"));
            let tmp = tempfile::tempdir().unwrap();
            let ext = Path::new(&fname).extension().and_then(|s| s.to_str()).unwrap_or("docx");
            let src = tmp.path().join(format!("input.{ext}"));
            let dst = tmp.path().join(format!("repaired.{ext}"));
            let _ = std::fs::write(&src, data);
            match repair_file(&src, &dst, style.font.as_deref(), style.font_size, refresh)
                .and_then(|_| std::fs::read(&dst).map_err(|e| e.to_string()))
            {
                Ok(out_bytes) => {
                    let stem = Path::new(&fname).file_stem().and_then(|s| s.to_str()).unwrap_or("doc");
                    let _ = req.respond(bytes_resp(
                        200,
                        out_bytes,
                        "application/octet-stream",
                        Some(&format!("{stem}.formatted.{ext}")),
                    ));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        (Method::Post, "/api/file-edit") => {
            let form = parse_request_body(&mut req);
            let Some((_, fname, data)) = form.files.into_iter().find(|(k, _, _)| k == "file") else {
                let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": "请选择文档。" })));
                return;
            };
            let eq_id = form.fields.get("id").map(String::as_str).unwrap_or("");
            let latex = form.fields.get("latex").map(String::as_str).unwrap_or("");
            let tmp = tempfile::tempdir().unwrap();
            let src = tmp.path().join("in.docx");
            let dst = tmp.path().join("out.docx");
            let _ = std::fs::write(&src, data);
            match latex_to_omml(latex)
                .and_then(|o| edit_word_equation(&src, &dst, eq_id, &o))
                .and_then(|_| std::fs::read(&dst).map_err(|e| e.to_string()))
            {
                Ok(out_bytes) => {
                    let stem = Path::new(&fname).file_stem().and_then(|s| s.to_str()).unwrap_or("doc");
                    let _ = req.respond(bytes_resp(200, out_bytes, "application/octet-stream", Some(&format!("{stem}.edited.docx"))));
                }
                Err(e) => {
                    let _ = req.respond(json_resp(400, serde_json::json!({ "ok": false, "error": e })));
                }
            }
        }
        // Serve embedded static Web UI assets
        (Method::Get, _) => {
            let rel = if path == "/" || path.is_empty() {
                "index.html"
            } else {
                path.trim_start_matches('/')
            };
            if let Some(asset) = StaticAssets::get(rel) {
                let mut r = Response::from_data(asset.data.into_owned()).with_status_code(StatusCode(200));
                r.add_header(Header::from_bytes("Content-Type", mime_for(rel)).unwrap());
                if rel.starts_with("assets/") || rel.starts_with("fonts/") || rel.starts_with("sounds/") {
                    r.add_header(Header::from_bytes("Cache-Control", "public, max-age=31536000, immutable").unwrap());
                }
                let _ = req.respond(r);
            } else {
                let _ = req.respond(json_resp(404, serde_json::json!({ "error": "Not found" })));
            }
        }
        _ => {
            let _ = req.respond(json_resp(404, serde_json::json!({ "error": "Not found" })));
        }
    }
}

pub fn start_http_server(port: u16, state: Arc<ServerState>) -> Result<(u16, Arc<Server>), String> {
    let server = Server::http(format!("127.0.0.1:{port}")).map_err(|e| format!("无法启动本地服务：{e}"))?;
    let bound_port = server.server_addr().to_ip().map(|a| a.port()).unwrap_or(port);
    let server = Arc::new(server);
    let srv_clone = Arc::clone(&server);
    std::thread::spawn(move || {
        for req in srv_clone.incoming_requests() {
            let st = Arc::clone(&state);
            std::thread::spawn(move || handle_request(req, st));
        }
    });
    Ok((bound_port, server))
}

pub fn serve_standalone(port: u16, launch: bool) -> Result<(), String> {
    let state = Arc::new(ServerState::standalone());
    let (bound, _server) = start_http_server(port, state)?;
    let url = format!("http://127.0.0.1:{bound}");
    println!("{url}");
    if launch {
        #[cfg(windows)]
        {
            let _ = std::process::Command::new("cmd")
                .args(["/c", "start", "", &url])
                .spawn();
        }
    }
    loop {
        std::thread::sleep(std::time::Duration::from_secs(3600));
    }
}
