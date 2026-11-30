//! Native Win32 + Edge WebView2 (`tao` + `wry`) persistent warm Ribbon host daemon.
//! Zero Python, desktop-isolated per session/desktop, sub-25ms popup latency, self-healing timeout.
use crate::server::{
    prepare_ribbon_session, start_http_server, write_atomic_json, DaemonCallbacks,
    RibbonSessionPayload, ServerState,
};
use crate::styles::app_data_dir;
use crate::updater::APP_VERSION;
use once_cell::sync::Lazy;
use rand::RngCore;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, AtomicIsize, Ordering};
use std::sync::Arc;
use std::time::{Duration, Instant};

const WINDOW_WIDTH: f64 = 1080.0;
const WINDOW_HEIGHT: f64 = 700.0;
const MIN_WIDTH: f64 = 820.0;
const MIN_HEIGHT: f64 = 540.0;
const INVISIBLE_SESSION_GRACE: Duration = Duration::from_secs(4);

static DESKTOP_KEY: Lazy<String> = Lazy::new(compute_desktop_key);

pub fn desktop_key() -> &'static str {
    &DESKTOP_KEY
}

pub fn daemon_state_path() -> PathBuf {
    app_data_dir().join(format!("ribbon-host-{}.json", desktop_key()))
}

fn webview_storage_dir() -> PathBuf {
    let key = desktop_key();
    let name = if key.ends_with("-WinSta0-Default") {
        "WebView".to_string()
    } else {
        format!("WebView-{key}")
    };
    app_data_dir().join(name)
}

#[cfg(windows)]
fn compute_desktop_key() -> String {
    use windows_sys::Win32::System::RemoteDesktop::ProcessIdToSessionId;
    use windows_sys::Win32::System::StationsAndDesktops::{
        GetProcessWindowStation, GetThreadDesktop, GetUserObjectInformationW, UOI_NAME,
    };
    use windows_sys::Win32::System::Threading::{GetCurrentProcessId, GetCurrentThreadId};

    unsafe fn obj_name(handle: *mut core::ffi::c_void) -> String {
        if handle.is_null() {
            return "unknown".into();
        }
        let mut buf = [0u16; 256];
        let mut needed: u32 = 0;
        let ok = GetUserObjectInformationW(
            handle,
            UOI_NAME as i32,
            buf.as_mut_ptr() as *mut core::ffi::c_void,
            (buf.len() * 2) as u32,
            &mut needed,
        );
        if ok == 0 {
            return "unknown".into();
        }
        let len = buf.iter().position(|&c| c == 0).unwrap_or(buf.len());
        let s = String::from_utf16_lossy(&buf[..len]);
        if s.is_empty() { "unknown".into() } else { s }
    }

    unsafe {
        let mut session: u32 = 0;
        ProcessIdToSessionId(GetCurrentProcessId(), &mut session);
        let station = obj_name(GetProcessWindowStation() as *mut _);
        let desktop = obj_name(GetThreadDesktop(GetCurrentThreadId()) as *mut _);
        let raw = format!("{session}-{station}-{desktop}");
        raw.chars()
            .map(|c| if c.is_ascii_alphanumeric() || c == '_' || c == '-' { c } else { '_' })
            .collect()
    }
}

#[cfg(not(windows))]
fn compute_desktop_key() -> String {
    "default".into()
}

#[cfg(windows)]
fn acquire_daemon_mutex() -> Option<*mut core::ffi::c_void> {
    use windows_sys::Win32::Foundation::{CloseHandle, GetLastError, ERROR_ALREADY_EXISTS};
    use windows_sys::Win32::System::Threading::CreateMutexW;
    let name: Vec<u16> = format!("Local\\FormulaEditorRibbonHostV2-{}\0", desktop_key())
        .encode_utf16()
        .collect();
    unsafe {
        let h = CreateMutexW(std::ptr::null(), 0, name.as_ptr());
        if h.is_null() {
            return None;
        }
        if GetLastError() == ERROR_ALREADY_EXISTS {
            CloseHandle(h);
            return None;
        }
        Some(h)
    }
}

#[cfg(windows)]
fn office_is_running_in_session() -> bool {
    use windows_sys::Win32::Foundation::{CloseHandle, INVALID_HANDLE_VALUE};
    use windows_sys::Win32::System::Diagnostics::ToolHelp::{
        CreateToolhelp32Snapshot, Process32FirstW, Process32NextW, PROCESSENTRY32W,
        TH32CS_SNAPPROCESS,
    };
    use windows_sys::Win32::System::RemoteDesktop::ProcessIdToSessionId;
    use windows_sys::Win32::System::Threading::GetCurrentProcessId;

    unsafe {
        let mut own_session: u32 = 0;
        ProcessIdToSessionId(GetCurrentProcessId(), &mut own_session);
        let snap = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
        if snap == INVALID_HANDLE_VALUE || snap.is_null() {
            return true;
        }
        let mut entry: PROCESSENTRY32W = std::mem::zeroed();
        entry.dwSize = std::mem::size_of::<PROCESSENTRY32W>() as u32;
        let mut found = false;
        if Process32FirstW(snap, &mut entry) != 0 {
            loop {
                let len = entry.szExeFile.iter().position(|&c| c == 0).unwrap_or(entry.szExeFile.len());
                let exe = String::from_utf16_lossy(&entry.szExeFile[..len]).to_ascii_lowercase();
                if exe == "winword.exe" || exe == "powerpnt.exe" {
                    let mut sess: u32 = 0;
                    if ProcessIdToSessionId(entry.th32ProcessID, &mut sess) == 0 || sess == own_session {
                        found = true;
                        break;
                    }
                }
                if Process32NextW(snap, &mut entry) == 0 {
                    break;
                }
            }
        }
        CloseHandle(snap);
        found
    }
}

#[cfg(windows)]
fn apply_exe_icon(hwnd: isize) {
    use windows_sys::Win32::System::LibraryLoader::GetModuleHandleW;
    use windows_sys::Win32::UI::WindowsAndMessaging::{
        LoadImageW, SendMessageW, ICON_BIG, ICON_SMALL, IMAGE_ICON, LR_DEFAULTSIZE, WM_SETICON,
    };
    if hwnd == 0 {
        return;
    }
    unsafe {
        let hmod = GetModuleHandleW(std::ptr::null());
        if hmod.is_null() {
            return;
        }
        // winres embeds the app icon at resource ID 1
        let icon = LoadImageW(hmod, 1 as *const u16, IMAGE_ICON, 0, 0, LR_DEFAULTSIZE);
        if !icon.is_null() {
            SendMessageW(hwnd as *mut _, WM_SETICON, ICON_SMALL as usize, icon as isize);
            SendMessageW(hwnd as *mut _, WM_SETICON, ICON_BIG as usize, icon as isize);
        }
    }
}

#[cfg(windows)]
fn set_window_owner(hwnd: isize, owner: isize) {
    use windows_sys::Win32::UI::WindowsAndMessaging::{IsWindow, SetWindowLongPtrW, GWLP_HWNDPARENT};
    if hwnd == 0 {
        return;
    }
    unsafe {
        let target = if owner != 0 && IsWindow(owner as *mut _) != 0 { owner } else { 0 };
        SetWindowLongPtrW(hwnd as *mut _, GWLP_HWNDPARENT, target);
    }
}

#[cfg(windows)]
fn center_over_owner(hwnd: isize, owner: isize) {
    use windows_sys::Win32::Foundation::RECT;
    use windows_sys::Win32::Graphics::Gdi::{GetMonitorInfoW, MonitorFromWindow, MONITORINFO, MONITOR_DEFAULTTONEAREST};
    use windows_sys::Win32::UI::WindowsAndMessaging::{
        GetWindowRect, IsWindow, SetWindowPos, SWP_NOACTIVATE, SWP_NOSIZE, SWP_NOZORDER,
    };
    if hwnd == 0 || owner == 0 {
        return;
    }
    unsafe {
        if IsWindow(owner as *mut _) == 0 {
            return;
        }
        let mut o_rect: RECT = std::mem::zeroed();
        let mut w_rect: RECT = std::mem::zeroed();
        if GetWindowRect(owner as *mut _, &mut o_rect) == 0 || GetWindowRect(hwnd as *mut _, &mut w_rect) == 0 {
            return;
        }
        let w = (w_rect.right - w_rect.left).max(WINDOW_WIDTH as i32);
        let h = (w_rect.bottom - w_rect.top).max(WINDOW_HEIGHT as i32);
        let mut x = o_rect.left + (o_rect.right - o_rect.left - w) / 2;
        let mut y = o_rect.top + (o_rect.bottom - o_rect.top - h) / 2;

        let mon = MonitorFromWindow(owner as *mut _, MONITOR_DEFAULTTONEAREST);
        let mut mi: MONITORINFO = std::mem::zeroed();
        mi.cbSize = std::mem::size_of::<MONITORINFO>() as u32;
        if GetMonitorInfoW(mon, &mut mi) != 0 {
            x = x.max(mi.rcWork.left).min(mi.rcWork.right - w);
            y = y.max(mi.rcWork.top).min(mi.rcWork.bottom - h);
        }
        SetWindowPos(hwnd as *mut _, std::ptr::null_mut(), x, y, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE);
    }
}

#[cfg(windows)]
fn is_hwnd_visible(hwnd: isize) -> bool {
    use windows_sys::Win32::UI::WindowsAndMessaging::{IsWindow, IsWindowVisible};
    hwnd != 0 && unsafe { IsWindow(hwnd as *mut _) != 0 && IsWindowVisible(hwnd as *mut _) != 0 }
}

#[cfg(windows)]
fn focus_hwnd(hwnd: isize) {
    use windows_sys::Win32::UI::WindowsAndMessaging::{IsWindow, SetForegroundWindow};
    if hwnd != 0 {
        unsafe {
            if IsWindow(hwnd as *mut _) != 0 {
                SetForegroundWindow(hwnd as *mut _);
            }
        }
    }
}

#[cfg(windows)]
#[derive(Debug)]
enum UiCommand {
    Open {
        title: String,
        owner: isize,
        payload_json: String,
    },
    Hide {
        return_owner: isize,
    },
    Shutdown,
}

#[cfg(windows)]
pub fn run_daemon() -> Result<(), String> {
    use tao::dpi::LogicalSize;
    use tao::event::{Event, WindowEvent};
    use tao::event_loop::{ControlFlow, EventLoopBuilder};
    use tao::platform::windows::WindowExtWindows;
    use tao::window::WindowBuilder;
    use wry::{WebContext, WebViewBuilder};

    let Some(mutex_handle) = acquire_daemon_mutex() else {
        return Ok(());
    };

    let mut token_bytes = [0u8; 24];
    rand::thread_rng().fill_bytes(&mut token_bytes);
    let token = hex::encode(token_bytes);
    let dom_ready = Arc::new(AtomicBool::new(false));
    let shutting_down = Arc::new(AtomicBool::new(false));
    let hwnd_atomic = Arc::new(AtomicIsize::new(0));

    let event_loop = EventLoopBuilder::<UiCommand>::with_user_event().build();
    let proxy = event_loop.create_proxy();

    let proxy_open = proxy.clone();
    let proxy_finish = proxy.clone();
    let proxy_shut = proxy.clone();
    let ready_flag = Arc::clone(&dom_ready);
    let hwnd_vis = Arc::clone(&hwnd_atomic);
    let shut_flag = Arc::clone(&shutting_down);

    let exe_dir = std::env::current_exe()
        .ok()
        .and_then(|p| p.parent().map(Path::to_path_buf))
        .unwrap_or_else(|| PathBuf::from("."));
    let fingerprint = format!("{APP_VERSION}-rust");

    let state = Arc::new(ServerState {
        db_path: crate::styles::style_database_path(),
        session: std::sync::Mutex::new(None),
        daemon: Some(DaemonCallbacks {
            token: token.clone(),
            desktop_key: desktop_key().to_string(),
            fingerprint: fingerprint.clone(),
            on_open: Box::new(move |session, payload: &RibbonSessionPayload| {
                let title = if session.mode == "edit" {
                    "编辑公式 · Formula Editor".to_string()
                } else {
                    "插入公式 · Formula Editor".to_string()
                };
                let payload_json = serde_json::to_string(payload).unwrap_or_else(|_| "{}".into());
                proxy_open
                    .send_event(UiCommand::Open {
                        title,
                        owner: session.owner,
                        payload_json,
                    })
                    .map_err(|_| "UI 事件循环已关闭。".to_string())
            }),
            on_finish: Box::new(move |session, _action| {
                let _ = proxy_finish.send_event(UiCommand::Hide { return_owner: session.owner });
            }),
            on_shutdown: Box::new(move || {
                shut_flag.store(true, Ordering::SeqCst);
                let _ = proxy_shut.send_event(UiCommand::Shutdown);
            }),
            is_ready: Box::new(move || ready_flag.load(Ordering::SeqCst)),
            is_visible: Box::new(move || is_hwnd_visible(hwnd_vis.load(Ordering::SeqCst))),
        }),
    });

    let (port, _server) = start_http_server(0, Arc::clone(&state))?;

    let window = WindowBuilder::new()
        .with_title("Formula Editor")
        .with_inner_size(LogicalSize::new(WINDOW_WIDTH, WINDOW_HEIGHT))
        .with_min_inner_size(LogicalSize::new(MIN_WIDTH, MIN_HEIGHT))
        .with_visible(false)
        .build(&event_loop)
        .map_err(|e| format!("无法创建编辑器窗口：{e}"))?;

    let hwnd = window.hwnd();
    apply_exe_icon(hwnd);
    hwnd_atomic.store(hwnd, Ordering::SeqCst);

    let mut web_context = WebContext::new(Some(webview_storage_dir()));
    let ready_on_load = Arc::clone(&dom_ready);
    let url = format!("http://127.0.0.1:{port}/#ribbon");
    let webview = WebViewBuilder::with_web_context(&mut web_context)
        .with_url(&url)
        .with_on_page_load_handler(move |ev, _| {
            if matches!(ev, wry::PageLoadEvent::Finished) {
                ready_on_load.store(true, Ordering::SeqCst);
            }
        })
        .build(&window)
        .map_err(|e| format!("无法初始化 WebView2：{e}"))?;

    // Write daemon state file atomically
    let state_file = daemon_state_path();
    let _ = write_atomic_json(
        &state_file,
        &serde_json::json!({
            "pid": std::process::id(),
            "port": port,
            "token": token,
            "version": APP_VERSION,
            "root": exe_dir.display().to_string(),
            "fingerprint": fingerprint,
            "desktop": desktop_key(),
        }),
    );

    // Watchdog: exit when no Office process runs in this session for 60s
    let wd_state = Arc::clone(&state);
    let wd_shut = Arc::clone(&shutting_down);
    let wd_proxy = proxy.clone();
    let wd_hwnd = Arc::clone(&hwnd_atomic);
    std::thread::spawn(move || {
        let mut absent = 0u32;
        while !wd_shut.load(Ordering::SeqCst) {
            std::thread::sleep(Duration::from_secs(20));
            if wd_state.has_active_session() || is_hwnd_visible(wd_hwnd.load(Ordering::SeqCst)) {
                absent = 0;
                continue;
            }
            if office_is_running_in_session() {
                absent = 0;
            } else {
                absent += 1;
                if absent >= 3 {
                    wd_shut.store(true, Ordering::SeqCst);
                    let _ = wd_proxy.send_event(UiCommand::Shutdown);
                    return;
                }
            }
        }
    });

    // Self-healing session guard: release Office if editor stays hidden > 4s
    let sg_state = Arc::clone(&state);
    let sg_shut = Arc::clone(&shutting_down);
    let sg_hwnd = Arc::clone(&hwnd_atomic);
    std::thread::spawn(move || {
        let mut hidden_since: Option<Instant> = None;
        while !sg_shut.load(Ordering::SeqCst) {
            std::thread::sleep(Duration::from_millis(500));
            if !sg_state.has_active_session() || is_hwnd_visible(sg_hwnd.load(Ordering::SeqCst)) {
                hidden_since = None;
                continue;
            }
            match hidden_since {
                None => hidden_since = Some(Instant::now()),
                Some(t) if t.elapsed() >= INVISIBLE_SESSION_GRACE => {
                    hidden_since = None;
                    sg_state.cancel_active_session();
                }
                _ => {}
            }
        }
    });

    let state_for_loop = Arc::clone(&state);
    let shut_for_loop = Arc::clone(&shutting_down);
    let mutex_raw = mutex_handle as isize;
    event_loop.run(move |event, _, control_flow| {
        *control_flow = ControlFlow::Wait;
        match event {
            Event::UserEvent(UiCommand::Open { title, owner, payload_json }) => {
                window.set_title(&title);
                let _ = webview.evaluate_script(&format!(
                    "window.__formulaEditorOpenSession && window.__formulaEditorOpenSession({payload_json})"
                ));
                set_window_owner(hwnd, owner);
                center_over_owner(hwnd, owner);
                window.set_visible(true);
                window.set_focus();
                focus_hwnd(hwnd);
            }
            Event::UserEvent(UiCommand::Hide { return_owner }) => {
                window.set_visible(false);
                set_window_owner(hwnd, 0);
                focus_hwnd(return_owner);
            }
            Event::UserEvent(UiCommand::Shutdown) => {
                let _ = std::fs::remove_file(&state_file);
                unsafe {
                    windows_sys::Win32::Foundation::CloseHandle(mutex_raw as *mut _);
                }
                *control_flow = ControlFlow::Exit;
            }
            Event::WindowEvent { event: WindowEvent::CloseRequested, .. } => {
                if shut_for_loop.load(Ordering::SeqCst) {
                    *control_flow = ControlFlow::Exit;
                } else {
                    let cancelled = state_for_loop.cancel_active_session();
                    window.set_visible(false);
                    set_window_owner(hwnd, 0);
                    if let Some(s) = cancelled {
                        focus_hwnd(s.owner);
                    }
                }
            }
            _ => {}
        }
    });
}

#[cfg(windows)]
pub fn run_one_shot(folder: &Path, host: &str, mode: &str, owner: isize, layout: &str) -> Result<(), String> {
    use tao::dpi::LogicalSize;
    use tao::event::{Event, WindowEvent};
    use tao::event_loop::{ControlFlow, EventLoopBuilder};
    use tao::platform::windows::WindowExtWindows;
    use tao::window::WindowBuilder;
    use wry::{WebContext, WebViewBuilder};

    let sess = prepare_ribbon_session(folder, host, mode, layout, owner)?;
    let event_loop = EventLoopBuilder::<UiCommand>::with_user_event().build();
    let proxy = event_loop.create_proxy();
    let title = if mode == "edit" { "编辑公式 · Formula Editor" } else { "插入公式 · Formula Editor" };

    let state = Arc::new(ServerState {
        db_path: crate::styles::style_database_path(),
        session: std::sync::Mutex::new(Some(sess)),
        daemon: Some(DaemonCallbacks {
            token: String::new(),
            desktop_key: desktop_key().to_string(),
            fingerprint: String::new(),
            on_open: Box::new(|_, _| Ok(())),
            on_finish: Box::new(move |_, _| {
                let _ = proxy.send_event(UiCommand::Shutdown);
            }),
            on_shutdown: Box::new(|| {}),
            is_ready: Box::new(|| true),
            is_visible: Box::new(|| true),
        }),
    });

    let (port, _server) = start_http_server(0, Arc::clone(&state))?;
    let window = WindowBuilder::new()
        .with_title(title)
        .with_inner_size(LogicalSize::new(WINDOW_WIDTH, WINDOW_HEIGHT))
        .with_min_inner_size(LogicalSize::new(MIN_WIDTH, MIN_HEIGHT))
        .build(&event_loop)
        .map_err(|e| format!("无法创建编辑器窗口：{e}"))?;

    let hwnd = window.hwnd();
    apply_exe_icon(hwnd);
    set_window_owner(hwnd, owner);
    center_over_owner(hwnd, owner);

    let mut web_context = WebContext::new(Some(folder.join("_webview")));
    let _webview = WebViewBuilder::with_web_context(&mut web_context)
        .with_url(&format!("http://127.0.0.1:{port}/#ribbon"))
        .build(&window)
        .map_err(|e| format!("无法初始化 WebView2：{e}"))?;

    event_loop.run(move |event, _, control_flow| {
        *control_flow = ControlFlow::Wait;
        match event {
            Event::UserEvent(UiCommand::Shutdown)
            | Event::WindowEvent { event: WindowEvent::CloseRequested, .. } => {
                state.cancel_active_session();
                *control_flow = ControlFlow::Exit;
            }
            _ => {}
        }
    });
}

#[cfg(not(windows))]
pub fn run_daemon() -> Result<(), String> {
    Err("Office Ribbon daemon is only supported on Windows.".into())
}

#[cfg(not(windows))]
pub fn run_one_shot(_folder: &Path, _host: &str, _mode: &str, _owner: isize, _layout: &str) -> Result<(), String> {
    Err("Office Ribbon window is only supported on Windows.".into())
}
