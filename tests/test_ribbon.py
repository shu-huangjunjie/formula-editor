import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import Mock

from formula_editor.equations import to_office_math
from formula_editor.office import insert_equation
from formula_editor.ribbon import app_icon_path, daemon_app, daemon_state_path, desktop_key, editor_app


class RibbonSessionTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.headers = {"X-Formula-Editor": "1"}

    def test_native_equation_no_changes(self):
        original = self.folder / "selection.pptx"
        insert_equation(None, original, to_office_math(r"\frac{x}{y}", "latex"))
        app = editor_app(self.folder, "powerpoint", "edit", Mock()).test_client()
        initial = app.get("/api/ribbon").get_json()
        self.assertEqual(initial["latex"], r"\frac{x}{y}")
        response = app.post("/api/ribbon", headers=self.headers,
                            data={"action": "apply", "latex": initial["latex"]})
        self.assertEqual(response.status_code, 200)
        self.assertFalse((self.folder / "result.pptx").exists())

    def test_failed_apply_can_cancel(self):
        app = editor_app(self.folder, "word", "insert", Mock()).test_client()
        self.assertEqual(app.get("/api/ribbon").get_json()["latex"], "")
        self.assertEqual(app.post("/api/ribbon", headers=self.headers,
                                  data={"action": "apply", "latex": ""}).status_code, 400)
        self.assertEqual(app.post("/api/ribbon", headers=self.headers,
                                  data={"action": "cancel"}).status_code, 200)
        self.assertFalse((self.folder / "result.docx").exists())

    def test_apply_once(self):
        app = editor_app(self.folder, "word", "insert", Mock()).test_client()
        data = {"action": "apply", "latex": "x+1"}
        self.assertEqual(app.post("/api/ribbon", headers=self.headers, data=data).status_code, 200)
        result = (self.folder / "result.docx").read_bytes()
        self.assertEqual(app.post("/api/ribbon", headers=self.headers, data=data).status_code, 409)
        self.assertEqual(result, (self.folder / "result.docx").read_bytes())

    def test_warm_daemon_reuses_host_across_sessions_and_guards_token(self):
        opened = []
        finished = []
        shutdown_called = Mock()
        app = daemon_app(
            token="secret-token",
            on_open=lambda session, payload: opened.append(payload),
            on_finish=lambda session, action: finished.append(action),
            on_shutdown=shutdown_called,
            is_ready=lambda: True,
            is_visible=lambda: bool(opened) and len(finished) < len(opened),
        )
        client = app.test_client()
        token_headers = {"X-Formula-Editor": "1", "X-Ribbon-Token": "secret-token"}

        # Reject missing/wrong token
        self.assertEqual(client.get("/api/daemon/ping").status_code, 403)
        ping = client.get("/api/daemon/ping", headers=token_headers).get_json()
        self.assertTrue(ping["ok"])
        self.assertTrue(ping["ready"])
        self.assertFalse(ping["busy"])

        # Idle state before first open
        idle = client.get("/api/ribbon").get_json()
        self.assertTrue(idle["idle"])

        # Session 1: insert chapter-numbered equation
        s1_dir = self.folder / "s1"
        s1_dir.mkdir()
        (s1_dir / "context.json").write_text(json.dumps({"font": "Times New Roman", "fontSize": 12, "layout": "chapter"}), encoding="utf-8")
        r1 = client.post("/api/daemon/open", headers=token_headers, json={
            "folder": str(s1_dir), "host": "word", "mode": "insert", "layout": "chapter", "owner": 0,
        })
        self.assertEqual(r1.status_code, 200)
        sid1 = r1.get_json()["sessionId"]
        self.assertEqual(opened[-1]["layout"], "chapter")
        self.assertEqual(opened[-1]["mode"], "insert")

        # Shutdown refuses while busy without force
        self.assertEqual(client.post("/api/daemon/shutdown", headers=token_headers, json={}).status_code, 409)

        # Apply session 1
        a1 = client.post("/api/ribbon", headers=self.headers, data={
            "action": "apply", "latex": r"\nabla \cdot \mathbf{u} = 0", "sessionId": sid1,
        })
        self.assertEqual(a1.status_code, 200)
        self.assertTrue((s1_dir / "result.docx").exists())
        self.assertTrue((s1_dir / "apply.json").exists())
        self.assertEqual(json.loads((s1_dir / "done.json").read_text(encoding="utf-8"))["action"], "apply")
        self.assertEqual(finished, ["apply"])

        # Session 2: cancel via window close helper
        s2_dir = self.folder / "s2"
        s2_dir.mkdir()
        r2 = client.post("/api/daemon/open", headers=token_headers, json={
            "folder": str(s2_dir), "host": "word", "mode": "insert", "layout": "display", "owner": 0,
        })
        self.assertEqual(r2.status_code, 200)
        app.cancel_active_session()
        self.assertEqual(json.loads((s2_dir / "done.json").read_text(encoding="utf-8"))["action"], "cancel")
        self.assertFalse(app.has_active_session())

        # App icon asset exists
        icon = app_icon_path()
        self.assertIsNotNone(icon)
        self.assertTrue(Path(icon).is_file())

        # Hosts are isolated per session/desktop so a window never opens on an unseen desktop.
        key = desktop_key()
        self.assertRegex(key, r"^[A-Za-z0-9_-]+$")
        self.assertIn(key, daemon_state_path().name)
        ping = client.get("/api/daemon/ping", headers=token_headers).get_json()
        self.assertEqual(ping["desktop"], key)
