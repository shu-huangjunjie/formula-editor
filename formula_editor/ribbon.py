"""Office Ribbon editor window and persistent warm host daemon."""
import argparse
import ctypes
from ctypes import wintypes
import hashlib
import json
import os
import re
import secrets
import sys
import threading
import time
from functools import lru_cache
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from flask import jsonify, request
from werkzeug.serving import make_server

from . import __version__
from .server import create_app
from .styles import read_style

_WINDOW_WIDTH = 1080
_WINDOW_HEIGHT = 700
_MIN_WIDTH = 820
_MIN_HEIGHT = 540
_DAEMON_MUTEX_PREFIX = "Local\\FormulaEditorRibbonHostV2-"
_OFFICE_HOSTS = frozenset({"winword.exe", "powerpnt.exe"})
_INTERACTIVE_DESKTOP_SUFFIX = "-WinSta0-Default"
# Cancel an open session whose editor window stays hidden this long, so Office never stays disabled.
_INVISIBLE_SESSION_GRACE = 4.0


def _app_data_dir():
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".local" / "share")
    folder = base / "Formula Editor"
    folder.mkdir(parents=True, exist_ok=True)
    return folder


@lru_cache(maxsize=1)
def desktop_key():
    """Session + window station + desktop of this process; must match the Office host's own key.

    A warm editor on another desktop would show its window where the user cannot see it while
    Office waits with its frame disabled, so every desktop gets its own isolated host.
    """
    if sys.platform != "win32":
        return "default"
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    user32.GetThreadDesktop.restype = ctypes.c_void_p
    user32.GetThreadDesktop.argtypes = [wintypes.DWORD]
    user32.GetProcessWindowStation.restype = ctypes.c_void_p
    user32.GetUserObjectInformationW.argtypes = [
        ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(wintypes.DWORD)]

    def object_name(handle):
        if not handle:
            return "unknown"
        buf = ctypes.create_unicode_buffer(256)
        needed = wintypes.DWORD()
        if not user32.GetUserObjectInformationW(handle, 2, buf, ctypes.sizeof(buf), ctypes.byref(needed)):
            return "unknown"
        return buf.value or "unknown"

    session = wintypes.DWORD()
    kernel32.ProcessIdToSessionId(kernel32.GetCurrentProcessId(), ctypes.byref(session))
    station = object_name(user32.GetProcessWindowStation())
    desktop = object_name(user32.GetThreadDesktop(kernel32.GetCurrentThreadId()))
    return re.sub(r"[^A-Za-z0-9_-]", "_", f"{session.value}-{station}-{desktop}")


def daemon_state_path():
    return _app_data_dir() / f"ribbon-host-{desktop_key()}.json"


def _daemon_mutex_name():
    return _DAEMON_MUTEX_PREFIX + desktop_key()


def _webview_storage_dir():
    # Keep the interactive desktop on the original profile so saved formulas and history survive.
    key = desktop_key()
    name = "WebView" if key.endswith(_INTERACTIVE_DESKTOP_SUFFIX) else f"WebView-{key}"
    return str(_app_data_dir() / name)


def app_icon_path():
    candidate = Path(__file__).parent / "static" / "app-icon.ico"
    return str(candidate) if candidate.is_file() else None


def code_fingerprint():
    """Detect code or frontend rebuilds so Office restarts a stale warm host automatically."""
    root = Path(__file__).resolve().parent
    h = hashlib.sha256()
    h.update(__version__.encode("utf-8"))
    for rel in ("ribbon.py", "server.py", "word.py", "static/index.html"):
        path = root / rel
        if path.exists():
            st = path.stat()
            h.update(f"{rel}:{st.st_mtime_ns}:{st.st_size};".encode("utf-8"))
    return h.hexdigest()[:16]


def read_selection(folder, host):
    """Convert only the selected native equation to LaTeX using Pandoc's texmath reader."""
    from .catalog import latex_previews
    from .equations import parse_xml
    from .office import NS, related_part, tag

    if host == "word":
        package = parse_xml((folder / "selection.xml").read_bytes())
        package_ns = "http://schemas.microsoft.com/office/2006/xmlPackage"
        parts = package.xpath("./pkg:part[@pkg:name='/word/document.xml']", namespaces={"pkg": package_ns})
        equations = parts[0].findall(".//m:oMath", NS) if parts else []
    else:
        with ZipFile(folder / "selection.pptx") as package:
            address = folder / "selection-index.json"
            if address.exists():
                selected = json.loads(address.read_text(encoding="utf-8"))
                main = related_part(package, "", rel_type="officeDocument")
                slides = parse_xml(package.read(main)).findall("p:sldIdLst/p:sldId", NS)
                slide_id = slides[selected["slide"] - 1].get(tag("r:id"))
                slide = parse_xml(package.read(related_part(package, main, rel_id=slide_id)))
                shapes = slide.xpath(".//p:cNvPr[@id=$id]/../..", namespaces=NS, id=str(selected["shape"]))
                equations = shapes[0].findall("p:txBody//a14:m//m:oMath", NS) if shapes else []
                index = selected["zone"] - 1
                equations = equations[index:index + 1]
            else:
                slide = parse_xml(package.read("ppt/slides/slide1.xml"))
                equations = slide.findall(".//a14:m//m:oMath", NS)
    if len(equations) != 1:
        raise ValueError("请选择一个 Office 原生公式。")
    latex = latex_previews(equations)[0]
    if latex is None:
        raise ValueError("无法读取所选公式的结构。")
    return latex


def _atomic_write_json(path, payload):
    path = Path(path)
    tmp = path.with_suffix(path.suffix + f".{os.getpid()}.tmp")
    tmp.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, path)


def _commit_session(session, action, form_data):
    """Execute apply or cancel for a ribbon session and write done.json atomically."""
    folder = session["folder"]
    host = session["host"]
    mode = session["mode"]
    initial = session["initial"]
    initial_style = session["initial_style"]
    host_style = session["host_style"]

    if action == "apply":
        from .equations import to_office_math
        from .office import insert_equation

        latex = form_data.get("latex", "")
        style = read_style({key: form_data.get(key, value) for key, value in initial_style.items()})
        replace = mode != "edit" or latex != initial
        with TemporaryDirectory(dir=folder) as scratch:
            scratch = Path(scratch)
            if replace:
                equation = to_office_math(latex, "latex")
                output = scratch / ("result.docx" if host == "word" else "result.pptx")
                font, size = style["font"], style["fontSize"]
                if mode == "edit":
                    font = font or initial_style["font"] or host_style.get("preserveFont")
                    size = size or initial_style["fontSize"]
                insert_equation(
                    None, output, equation,
                    clipboard_fragment=host == "powerpoint" and mode == "edit",
                    font=font, font_size=size,
                )
                os.replace(output, folder / output.name)
            decision = scratch / "apply.json"
            decision.write_text(json.dumps(dict(style, replace=replace)), encoding="utf-8")
            os.replace(decision, folder / decision.name)
    _atomic_write_json(folder / "done.json", {"action": action})


def _prepare_session(folder, host, mode, layout="", owner=0):
    folder = Path(folder)
    initial = read_selection(folder, host) if mode == "edit" else ""
    context = folder / "context.json"
    host_style = json.loads(context.read_text(encoding="utf-8-sig")) if context.exists() else {}
    initial_style = read_style(host_style, new_equation=mode == "insert")
    effective_layout = layout or host_style.get("layout") or ""
    return {
        "sessionId": secrets.token_hex(8),
        "folder": folder,
        "host": host,
        "mode": mode,
        "layout": effective_layout,
        "owner": int(owner or 0),
        "initial": initial,
        "host_style": host_style,
        "initial_style": initial_style,
        "finished": False,
    }


def _session_payload(session):
    if session is None:
        return {
            "idle": True,
            "sessionId": "",
            "host": "word",
            "mode": "insert",
            "layout": "",
            "latex": "",
            **read_style({}, new_equation=True),
        }
    return {
        "idle": False,
        "sessionId": session["sessionId"],
        "host": session["host"],
        "mode": session["mode"],
        "layout": session["layout"],
        "latex": session["initial"],
        **session["initial_style"],
    }


def editor_app(folder, host, mode, close, *, layout=""):
    """Single-session Flask app (used by direct launch and unit tests)."""
    session = _prepare_session(folder, host, mode, layout=layout)
    app = create_app()

    @app.route("/api/ribbon", methods=["GET", "POST"])
    def ribbon():
        if request.method == "GET":
            return jsonify(**_session_payload(session))
        if session["finished"]:
            return jsonify(error="此编辑窗口已经提交。"), 409
        action = request.form.get("action")
        if action not in ("apply", "cancel"):
            return jsonify(error="未知操作。"), 400
        try:
            _commit_session(session, action, request.form)
        except Exception as error:
            return jsonify(error=str(error)), 400
        session["finished"] = True
        threading.Timer(0.03, close).start()
        return jsonify(ok=True)

    return app


def daemon_app(*, token, on_open, on_finish, on_shutdown, is_ready, is_visible):
    """Multi-session Flask app backing the persistent warm Ribbon host window."""
    app = create_app()
    state = {"session": None}
    lock = threading.Lock()
    fingerprint = code_fingerprint()

    def _check_token():
        return secrets.compare_digest(request.headers.get("X-Ribbon-Token", ""), token)

    @app.get("/api/daemon/ping")
    def daemon_ping():
        if not _check_token():
            return jsonify(error="unauthorized"), 403
        with lock:
            busy = state["session"] is not None and not state["session"]["finished"]
        return jsonify(
            ok=True,
            pid=os.getpid(),
            version=__version__,
            fingerprint=fingerprint,
            desktop=desktop_key(),
            ready=bool(is_ready()),
            busy=busy,
            visible=bool(is_visible()),
        )

    @app.post("/api/daemon/open")
    def daemon_open():
        if not _check_token():
            return jsonify(error="unauthorized"), 403
        data = request.get_json(silent=True) or {}
        folder = data.get("folder")
        host = data.get("host")
        mode = data.get("mode")
        layout = data.get("layout") or ""
        owner = int(data.get("owner") or 0)
        if not folder or host not in ("word", "powerpoint") or mode not in ("insert", "edit"):
            return jsonify(ok=False, error="invalid session arguments"), 400
        try:
            session = _prepare_session(folder, host, mode, layout=layout, owner=owner)
        except Exception as error:
            try:
                (Path(folder) / "error.txt").write_text(str(error), encoding="utf-8")
                _atomic_write_json(Path(folder) / "done.json", {"action": "error"})
            except OSError:
                pass
            return jsonify(ok=False, error=str(error)), 400

        with lock:
            prev = state["session"]
            if prev is not None and not prev["finished"]:
                prev["finished"] = True
                try:
                    _atomic_write_json(prev["folder"] / "done.json", {"action": "cancel"})
                except OSError:
                    pass
            state["session"] = session

        payload = _session_payload(session)
        try:
            on_open(session, payload)
        except Exception as error:
            with lock:
                if state["session"] is session:
                    session["finished"] = True
                    state["session"] = None
            return jsonify(ok=False, error=str(error)), 500
        return jsonify(ok=True, pid=os.getpid(), sessionId=session["sessionId"])

    @app.post("/api/daemon/shutdown")
    def daemon_shutdown():
        if not _check_token():
            return jsonify(error="unauthorized"), 403
        force = bool((request.get_json(silent=True) or {}).get("force"))
        with lock:
            busy = state["session"] is not None and not state["session"]["finished"]
        if busy and not force:
            return jsonify(ok=False, busy=True, error="编辑器当前正在使用中。"), 409
        threading.Timer(0.02, on_shutdown).start()
        return jsonify(ok=True)

    @app.route("/api/ribbon", methods=["GET", "POST"])
    def ribbon():
        if request.method == "GET":
            with lock:
                current = state["session"]
            return jsonify(**_session_payload(current))
        with lock:
            session = state["session"]
            if session is None or session["finished"]:
                return jsonify(error="当前没有活动的编辑会话。"), 409
            req_sid = request.form.get("sessionId")
            if req_sid and req_sid != session["sessionId"]:
                return jsonify(error="会话已更新，请重试。"), 409
        action = request.form.get("action")
        if action not in ("apply", "cancel"):
            return jsonify(error="未知操作。"), 400
        try:
            _commit_session(session, action, request.form)
        except Exception as error:
            return jsonify(error=str(error)), 400
        with lock:
            session["finished"] = True
            state["session"] = None
        on_finish(session, action)
        return jsonify(ok=True)

    def cancel_active_session():
        with lock:
            session = state["session"]
            if session is None or session["finished"]:
                return None
            session["finished"] = True
            state["session"] = None
        try:
            _atomic_write_json(session["folder"] / "done.json", {"action": "cancel"})
        except OSError:
            pass
        return session

    def has_active_session():
        with lock:
            return state["session"] is not None and not state["session"]["finished"]

    app.cancel_active_session = cancel_active_session
    app.has_active_session = has_active_session
    return app


def _set_window_owner(handle, owner):
    if sys.platform != "win32" or not handle:
        return
    gwl_hwndparent = -8
    user32 = ctypes.windll.user32
    setter = getattr(user32, "SetWindowLongPtrW", None) or user32.SetWindowLongW
    setter.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_ssize_t]
    setter.restype = ctypes.c_ssize_t
    target = int(owner) if owner and user32.IsWindow(int(owner)) else 0
    setter(int(handle), gwl_hwndparent, target)


def _center_over_owner(window, owner):
    if sys.platform != "win32" or not owner:
        return
    import win32api
    import win32con
    import win32gui

    if not win32gui.IsWindow(int(owner)):
        return
    try:
        ol, ot, or_, ob = win32gui.GetWindowRect(int(owner))
        handle = window.native.Handle.ToInt64()
        wl, wt, wr, wb = win32gui.GetWindowRect(handle)
        w = max(wr - wl, _WINDOW_WIDTH)
        h = max(wb - wt, _WINDOW_HEIGHT)
        x = ol + (or_ - ol - w) // 2
        y = ot + (ob - ot - h) // 2
        monitor = win32api.MonitorFromWindow(int(owner), win32con.MONITOR_DEFAULTTONEAREST)
        ml, mt, mr, mb = win32api.GetMonitorInfo(monitor)["Work"]
        x = max(ml, min(x, mr - w))
        y = max(mt, min(y, mb - h))
        win32gui.SetWindowPos(handle, 0, int(x), int(y), 0, 0,
                              win32con.SWP_NOSIZE | win32con.SWP_NOZORDER | win32con.SWP_NOACTIVATE)
    except Exception:
        pass


def _invoke_ui(window, fn):
    form = getattr(window, "native", None)
    if form is None:
        return
    if getattr(form, "InvokeRequired", False):
        import System
        form.Invoke(System.Action(fn))
    else:
        fn()


def _office_is_running():
    """Lightweight Win32 snapshot check for WINWORD.EXE / POWERPNT.EXE in this logon session."""
    if sys.platform != "win32":
        return True
    TH32CS_SNAPPROCESS = 0x00000002

    class PROCESSENTRY32W(ctypes.Structure):
        _fields_ = [
            ("dwSize", wintypes.DWORD),
            ("cntUsage", wintypes.DWORD),
            ("th32ProcessID", wintypes.DWORD),
            ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
            ("th32ModuleID", wintypes.DWORD),
            ("cntThreads", wintypes.DWORD),
            ("th32ParentProcessID", wintypes.DWORD),
            ("pcPriClassBase", ctypes.c_long),
            ("dwFlags", wintypes.DWORD),
            ("szExeFile", wintypes.WCHAR * 260),
        ]

    kernel32 = ctypes.windll.kernel32
    kernel32.CreateToolhelp32Snapshot.restype = ctypes.c_void_p
    own_session = wintypes.DWORD()
    kernel32.ProcessIdToSessionId(kernel32.GetCurrentProcessId(), ctypes.byref(own_session))
    snap = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
    if not snap or snap == ctypes.c_void_p(-1).value:
        return True
    try:
        entry = PROCESSENTRY32W()
        entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
        if not kernel32.Process32FirstW(ctypes.c_void_p(snap), ctypes.byref(entry)):
            return True
        while True:
            if entry.szExeFile.lower() in _OFFICE_HOSTS:
                session = wintypes.DWORD()
                if (not kernel32.ProcessIdToSessionId(entry.th32ProcessID, ctypes.byref(session))
                        or session.value == own_session.value):
                    return True
            if not kernel32.Process32NextW(ctypes.c_void_p(snap), ctypes.byref(entry)):
                break
        return False
    finally:
        kernel32.CloseHandle(ctypes.c_void_p(snap))


def _acquire_daemon_mutex():
    if sys.platform != "win32":
        return 1
    kernel32 = ctypes.windll.kernel32
    kernel32.CreateMutexW.restype = ctypes.c_void_p
    handle = kernel32.CreateMutexW(None, False, _daemon_mutex_name())
    if not handle:
        return None
    if kernel32.GetLastError() == 183:  # ERROR_ALREADY_EXISTS
        kernel32.CloseHandle(ctypes.c_void_p(handle))
        return None
    return handle


def _daemon_mutex_held():
    if sys.platform != "win32":
        return False
    kernel32 = ctypes.windll.kernel32
    kernel32.OpenMutexW.restype = ctypes.c_void_p
    handle = kernel32.OpenMutexW(0x00100000, False, _daemon_mutex_name())  # SYNCHRONIZE
    if handle:
        kernel32.CloseHandle(ctypes.c_void_p(handle))
        return True
    return False


def _prewarm_backend():
    """Import heavy conversion modules and warm font cache while hidden."""
    try:
        from .styles import installed_fonts
        installed_fonts()
        from . import equations, office  # noqa: F401
    except Exception:
        pass


def run_daemon():
    """Start the persistent hidden WebView2 editor host so Word/PPT popups open instantaneously."""
    mutex = _acquire_daemon_mutex()
    if not mutex:
        return

    import webview
    import win32gui

    token = secrets.token_hex(24)
    window_ready = threading.Event()
    dom_ready = threading.Event()
    shutting_down = threading.Event()
    state_file = daemon_state_path()
    window_holder = {"window": None, "hwnd": 0}

    def is_visible():
        # Win32 query is thread-safe; WinForms properties must not be read off the UI thread.
        hwnd = window_holder["hwnd"]
        return bool(hwnd and win32gui.IsWindow(hwnd) and win32gui.IsWindowVisible(hwnd))

    def hide_window(return_owner=0):
        w = window_holder["window"]
        if w is None or getattr(w, "native", None) is None:
            return
        def _do_hide():
            try:
                handle = w.native.Handle.ToInt64()
                w.native.Hide()
                _set_window_owner(handle, 0)
                if return_owner and win32gui.IsWindow(int(return_owner)):
                    try:
                        win32gui.SetForegroundWindow(int(return_owner))
                    except Exception:
                        pass
            except Exception:
                pass
        _invoke_ui(w, _do_hide)

    def open_session(session, payload):
        if not window_ready.wait(10.0):
            raise RuntimeError("Editor window initialization timed out.")
        w = window_holder["window"]
        if w is None or getattr(w, "native", None) is None:
            raise RuntimeError("Editor window is not initialized.")
        # Wait briefly for initial DOM load on first-ever cold boot so evaluate_js succeeds immediately.
        dom_ready.wait(2.5)
        title = ("编辑公式" if session["mode"] == "edit" else "插入公式") + " · Formula Editor"
        owner = session["owner"]

        def _do_show():
            handle = w.native.Handle.ToInt64()
            w.native.Text = title
            _set_window_owner(handle, owner)
            _center_over_owner(w, owner)
            w.native.Show()
            w.native.Activate()
            try:
                win32gui.SetForegroundWindow(handle)
            except Exception:
                pass

        if dom_ready.is_set():
            try:
                js_payload = json.dumps(payload, ensure_ascii=False)
                w.evaluate_js(
                    f"window.__formulaEditorOpenSession && window.__formulaEditorOpenSession({js_payload})"
                )
            except Exception:
                pass
        _invoke_ui(w, _do_show)

    def finish_session(session, _action):
        hide_window(session.get("owner", 0))

    def trigger_shutdown():
        if shutting_down.is_set():
            return
        shutting_down.set()
        w = window_holder["window"]
        if w is not None:
            try:
                w.destroy()
            except Exception:
                pass

    app = daemon_app(
        token=token,
        on_open=open_session,
        on_finish=finish_session,
        on_shutdown=trigger_shutdown,
        is_ready=dom_ready.is_set,
        is_visible=is_visible,
    )
    server = make_server("127.0.0.1", 0, app, threaded=True)
    port = server.server_port

    window = webview.create_window(
        "Formula Editor",
        f"http://127.0.0.1:{port}/#ribbon",
        width=_WINDOW_WIDTH,
        height=_WINDOW_HEIGHT,
        min_size=(_MIN_WIDTH, _MIN_HEIGHT),
        hidden=True,
        text_select=True,
    )
    window_holder["window"] = window

    def on_before_show():
        try:
            window_holder["hwnd"] = int(window.native.Handle.ToInt64())
        except Exception:
            pass
        window_ready.set()

    def on_loaded():
        if not window_holder["hwnd"]:
            try:
                window_holder["hwnd"] = int(window.native.Handle.ToInt64())
            except Exception:
                pass
        window_ready.set()
        dom_ready.set()

    def on_closing():
        if shutting_down.is_set():
            return True
        cancelled = app.cancel_active_session()
        hide_window(cancelled.get("owner", 0) if cancelled else 0)
        return False

    window.events.before_show += on_before_show
    window.events.loaded += on_loaded
    window.events.closing += on_closing

    worker = threading.Thread(target=server.serve_forever, daemon=True)
    worker.start()
    threading.Thread(target=_prewarm_backend, daemon=True).start()

    _atomic_write_json(state_file, {
        "pid": os.getpid(),
        "port": port,
        "token": token,
        "version": __version__,
        "root": str(Path(__file__).resolve().parent.parent),
        "fingerprint": code_fingerprint(),
        "desktop": desktop_key(),
    })

    def watchdog():
        absent_ticks = 0
        while not shutting_down.wait(20.0):
            if app.has_active_session() or is_visible():
                absent_ticks = 0
                continue
            if _office_is_running():
                absent_ticks = 0
            else:
                absent_ticks += 1
                if absent_ticks >= 3:
                    trigger_shutdown()
                    return

    def session_guard():
        """Release Office if an active session's editor window is not on screen."""
        hidden_since = None
        while not shutting_down.wait(0.5):
            if not app.has_active_session() or is_visible():
                hidden_since = None
                continue
            now = time.monotonic()
            if hidden_since is None:
                hidden_since = now
            elif now - hidden_since >= _INVISIBLE_SESSION_GRACE:
                hidden_since = None
                app.cancel_active_session()

    threading.Thread(target=watchdog, daemon=True).start()
    threading.Thread(target=session_guard, daemon=True).start()

    try:
        webview.start(
            gui="edgechromium",
            private_mode=False,
            storage_path=_webview_storage_dir(),
            icon=app_icon_path(),
        )
    finally:
        shutting_down.set()
        try:
            if state_file.exists():
                cur = json.loads(state_file.read_text(encoding="utf-8"))
                if cur.get("pid") == os.getpid():
                    state_file.unlink()
        except Exception:
            pass
        server.shutdown()
        server.server_close()
        if sys.platform == "win32" and mutex:
            ctypes.windll.kernel32.CloseHandle(mutex)


def run(folder, host, mode, owner, *, layout=""):
    """Fallback single-session launch (also keeps direct CLI invocation working)."""
    import webview

    app = editor_app(folder, host, mode, lambda: window.destroy(), layout=layout)
    server = make_server("127.0.0.1", 0, app, threaded=True)
    title = ("编辑公式" if mode == "edit" else "插入公式") + " · Formula Editor"
    window = webview.create_window(
        title,
        f"http://127.0.0.1:{server.server_port}/#ribbon",
        width=_WINDOW_WIDTH,
        height=_WINDOW_HEIGHT,
        min_size=(_MIN_WIDTH, _MIN_HEIGHT),
        text_select=True,
    )

    def assign_owner():
        handle = window.native.Handle.ToInt64()
        _set_window_owner(handle, owner)
        _center_over_owner(window, owner)

    window.events.shown += assign_owner
    worker = threading.Thread(target=server.serve_forever, daemon=True)
    worker.start()
    try:
        # Avoid WebView2 0x800700AA storage lock when the warm daemon already owns default WebView storage.
        storage = str(Path(folder) / "_webview") if _daemon_mutex_held() else _webview_storage_dir()
        webview.start(
            gui="edgechromium",
            private_mode=False,
            storage_path=storage,
            icon=app_icon_path(),
        )
    finally:
        server.shutdown()
        server.server_close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--daemon", action="store_true", help="Run persistent warm editor host.")
    parser.add_argument("folder", nargs="?", type=Path)
    parser.add_argument("host", nargs="?", choices=["word", "powerpoint"])
    parser.add_argument("mode", nargs="?", choices=["insert", "edit"])
    parser.add_argument("owner", nargs="?", type=int, default=0)
    parser.add_argument("--layout", default="")
    args = parser.parse_args()
    try:
        if args.daemon:
            run_daemon()
        else:
            if args.folder is None or args.host is None or args.mode is None:
                parser.error("folder, host, and mode are required unless --daemon is set.")
            run(args.folder, args.host, args.mode, args.owner, layout=args.layout)
    except Exception as error:
        if args.folder is not None:
            (args.folder / "error.txt").write_text(str(error), encoding="utf-8")
        sys.exit(1)
