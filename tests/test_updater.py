"""Tests for GitHub Releases update checker, SHA-256 verification, and safe bundle extraction."""
import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from formula_editor import __version__
from formula_editor.updater import (apply_update, check_update, get_update_repo,
                                    is_newer_version, parse_semver, save_update_repo)


class UpdaterTests(unittest.TestCase):
    def setUp(self):
        td = tempfile.TemporaryDirectory()
        self.addCleanup(td.cleanup)
        self.root = Path(td.name)

    def test_semver_comparison(self):
        self.assertTrue(is_newer_version("0.2.1", "0.2.0"))
        self.assertTrue(is_newer_version("v1.0.0", "0.9.9"))
        self.assertFalse(is_newer_version("0.2.0", "0.2.0"))
        self.assertFalse(is_newer_version("0.1.9", "0.2.0"))
        self.assertTrue(is_newer_version("0.2.0", "0.2.0-beta.1"))
        self.assertEqual(parse_semver("v1.2.3")[:3], (1, 2, 3))
        with self.assertRaises(ValueError):
            parse_semver("not-a-version")

    def test_repo_validation_and_persistence(self):
        cfg = self.root / "updater.json"
        with patch("formula_editor.updater.updater_config_path", return_value=cfg):
            self.assertEqual(save_update_repo("shu-huangjunjie/formula-editor"), "shu-huangjunjie/formula-editor")
            self.assertEqual(get_update_repo(), "shu-huangjunjie/formula-editor")
            with self.assertRaises(ValueError):
                save_update_repo("invalid repo url")

    def test_check_update_reads_latest_json_manifest(self):
        manifest = {
            "version": "9.9.9",
            "tag": "v9.9.9",
            "notes": "- Added shiny feature",
            "pub_date": "2026-12-01T00:00:00Z",
            "platforms": {
                "windows-portable": {
                    "url": "https://example.com/FormulaEditor-9.9.9-Windows-portable.zip",
                    "sha256": "a" * 64,
                }
            },
        }
        with patch("formula_editor.updater._http_get_json", return_value=manifest):
            info = check_update("shu-huangjunjie/formula-editor")
        self.assertTrue(info["updateAvailable"])
        self.assertEqual(info["currentVersion"], __version__)
        self.assertEqual(info["latestVersion"], "9.9.9")
        self.assertEqual(info["sha256"], "a" * 64)
        self.assertIn("9.9.9", info["downloadUrl"])

        # Architecture-specific platform selection (x64 vs arm64)
        arch_manifest = {
            "version": "9.9.9",
            "tag": "v9.9.9",
            "url": "https://example.com/fallback.zip",
            "sha256": "0" * 64,
            "platforms": {
                "windows-x86_64": {
                    "url": "https://example.com/FormulaEditor-9.9.9-Windows-x64-portable.zip",
                    "sha256": "1" * 64,
                    "installerUrl": "https://example.com/FormulaEditor-9.9.9-Windows-x64-Setup.exe",
                },
                "windows-aarch64": {
                    "url": "https://example.com/FormulaEditor-9.9.9-Windows-arm64-portable.zip",
                    "sha256": "2" * 64,
                    "installerUrl": "https://example.com/FormulaEditor-9.9.9-Windows-arm64-Setup.exe",
                },
            },
        }
        with patch("formula_editor.updater._http_get_json", return_value=arch_manifest), \
             patch("formula_editor.updater.current_platform_key", return_value="windows-aarch64"):
            arm_info = check_update("shu-huangjunjie/formula-editor")
        self.assertIn("arm64-portable.zip", arm_info["downloadUrl"])
        self.assertIn("arm64-Setup.exe", arm_info["installerUrl"])
        self.assertEqual(arm_info["sha256"], "2" * 64)
        with patch("formula_editor.updater._http_get_json", return_value=arch_manifest), \
             patch("formula_editor.updater.current_platform_key", return_value="windows-x86_64"):
            x64_info = check_update("shu-huangjunjie/formula-editor")
        self.assertIn("x64-portable.zip", x64_info["downloadUrl"])
        self.assertIn("x64-Setup.exe", x64_info["installerUrl"])
        self.assertEqual(x64_info["sha256"], "1" * 64)

    def test_apply_update_verifies_sha256_blocks_zip_slip_and_preserves_venv(self):
        target = self.root / "install"
        (target / "formula_editor").mkdir(parents=True)
        (target / ".venv").mkdir(parents=True)
        (target / "formula_editor" / "__init__.py").write_text('__version__ = "0.1.0"\n', encoding="utf-8")
        (target / ".venv" / "marker.txt").write_text("keep-me", encoding="utf-8")

        # 1. Valid bundle
        good_zip = self.root / "good.zip"
        with ZipFile(good_zip, "w") as z:
            z.writestr("formula_editor/__init__.py", '__version__ = "0.2.1"\n')
            z.writestr("README.md", "# Updated\n")
            z.writestr("ignored_extra.txt", "should not be written")
        good_sha = hashlib.sha256(good_zip.read_bytes()).hexdigest()

        # Bad checksum must abort cleanly
        with self.assertRaisesRegex(ValueError, "SHA-256"):
            apply_update(
                reload_ribbon=False, target_root=target,
                download_url=str(good_zip), expected_sha256="0" * 64, new_version="0.2.1",
            )
        self.assertIn("0.1.0", (target / "formula_editor" / "__init__.py").read_text(encoding="utf-8"))

        # Zip-slip path traversal must be rejected
        evil_zip = self.root / "evil.zip"
        with ZipFile(evil_zip, "w") as z:
            z.writestr("formula_editor/__init__.py", '__version__ = "0.2.1"\n')
            z.writestr("../escape.txt", "pwn")
        with self.assertRaisesRegex(ValueError, "非法路径"):
            apply_update(
                reload_ribbon=False, target_root=target,
                download_url=str(evil_zip), expected_sha256=None, new_version="0.2.1",
            )

        # Valid update succeeds, preserves .venv, ignores non-whitelisted files
        res = apply_update(
            reload_ribbon=False, target_root=target,
            download_url=str(good_zip), expected_sha256=good_sha, new_version="0.2.1",
        )
        self.assertTrue(res["updated"])
        self.assertIn("0.2.1", (target / "formula_editor" / "__init__.py").read_text(encoding="utf-8"))
        self.assertEqual((target / ".venv" / "marker.txt").read_text(encoding="utf-8"), "keep-me")
        self.assertFalse((target / "ignored_extra.txt").exists())


if __name__ == "__main__":
    unittest.main()
