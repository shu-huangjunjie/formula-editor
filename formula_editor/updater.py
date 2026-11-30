"""GitHub Releases update checker and verified in-place self-updater."""
import hashlib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.error
import urllib.request
from pathlib import Path
from zipfile import ZipFile

from . import DEFAULT_GITHUB_REPO, __version__

_REPO_RE = re.compile(r"^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$")
_SEMVER_RE = re.compile(r"^v?(\d+)\.(\d+)\.(\d+)(?:-([0-9A-Za-z.-]+))?$")
_ALLOWED_ROOT_DIRS = frozenset({"formula_editor", "office-ribbon", "scripts", "web"})
_ALLOWED_ROOT_FILES = frozenset({"pyproject.toml", "formula.cmd", "README.md", "LICENSE", ".gitignore"})


def project_root():
    return Path(__file__).resolve().parent.parent


def updater_config_path():
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".local" / "share")
    return base / "Formula Editor" / "updater.json"


def get_update_repo(explicit=None):
    if explicit and explicit.strip():
        repo = explicit.strip()
    elif os.environ.get("FORMULA_UPDATE_REPO", "").strip():
        repo = os.environ["FORMULA_UPDATE_REPO"].strip()
    else:
        repo = DEFAULT_GITHUB_REPO
        cfg = updater_config_path()
        if cfg.is_file():
            try:
                saved = json.loads(cfg.read_text(encoding="utf-8")).get("repo", "").strip()
                if saved:
                    repo = saved
            except (OSError, ValueError):
                pass
    if not _REPO_RE.fullmatch(repo):
        raise ValueError("GitHub 仓库格式应为 owner/repo（例如 shu-huangjunjie/formula-editor）。")
    return repo


def save_update_repo(repo):
    clean = get_update_repo(repo)
    cfg = updater_config_path()
    cfg.parent.mkdir(parents=True, exist_ok=True)
    cfg.write_text(json.dumps({"repo": clean}, ensure_ascii=False, indent=2), encoding="utf-8")
    return clean


def parse_semver(version):
    match = _SEMVER_RE.fullmatch((version or "").strip())
    if not match:
        raise ValueError(f"无法解析版本号：{version}")
    major, minor, patch = int(match.group(1)), int(match.group(2)), int(match.group(3))
    pre = match.group(4) or ""
    # Final release (pre == '') sorts higher than any prerelease of same major.minor.patch.
    return (major, minor, patch, 1 if not pre else 0, pre)


def is_newer_version(remote_version, local_version=__version__):
    return parse_semver(remote_version) > parse_semver(local_version)


def _http_get_json(url, timeout=12):
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": f"FormulaEditor/{__version__}",
            "Accept": "application/json",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _format_network_error(error, repo):
    if isinstance(error, urllib.error.HTTPError):
        if error.code == 404:
            return (
                f"尚未在 GitHub Releases（{repo}）检测到已发布的版本或 latest.json。"
                "请先推送首个 v* 标签触发 GitHub Actions 自动发版。"
            )
        return f"请求 GitHub 更新服务失败（HTTP {error.code}）：{error.reason}"
    return f"无法连接到 GitHub 更新服务器，请检查网络或代理设置。（{error}）"


def current_platform_key():
    """Return the manifest platform key matching this Windows host (x64 vs ARM64)."""
    arch = (
        os.environ.get("PROCESSOR_ARCHITEW6432")
        or os.environ.get("PROCESSOR_ARCHITECTURE")
        or platform.machine()
        or ""
    ).lower()
    if "arm64" in arch or "aarch64" in arch:
        return "windows-aarch64"
    return "windows-x86_64"


def check_update(repo=None, *, timeout=12):
    """Check GitHub Releases (latest.json first, API fallback) for a newer version."""
    slug = get_update_repo(repo)
    latest_json_url = f"https://github.com/{slug}/releases/latest/download/latest.json"
    releases_url = f"https://github.com/{slug}/releases"
    platform_key = current_platform_key()

    manifest = None
    source = "latest.json"
    try:
        manifest = _http_get_json(latest_json_url, timeout=timeout)
    except urllib.error.HTTPError as err:
        if err.code != 404:
            raise ValueError(_format_network_error(err, slug)) from err
    except (OSError, ValueError) as err:
        raise ValueError(_format_network_error(err, slug)) from err

    installer_url = ""
    if manifest is not None:
        latest_ver = str(manifest.get("version") or "").lstrip("v").strip()
        if not latest_ver:
            raise ValueError("更新清单 latest.json 缺少 version 字段。")
        tag = str(manifest.get("tag") or f"v{latest_ver}")
        download_url = ""
        sha256 = ""
        platforms = manifest.get("platforms") or {}
        if isinstance(platforms, dict):
            fallback_order = (platform_key, "windows-portable", "windows-any", "windows-x86_64", "windows-aarch64")
            for key in fallback_order:
                entry = platforms.get(key)
                if isinstance(entry, dict) and entry.get("url"):
                    download_url = entry["url"]
                    sha256 = (entry.get("sha256") or "").strip().lower()
                    installer_url = str(entry.get("installerUrl") or "")
                    break
        if not download_url:
            download_url = manifest.get("url") or ""
            sha256 = (manifest.get("sha256") or "").strip().lower()
        notes = str(manifest.get("notes") or "")
        pub_date = str(manifest.get("pub_date") or "")
    else:
        # Fallback to GitHub Releases REST API when latest.json isn't published yet
        source = "github-api"
        api_url = f"https://api.github.com/repos/{slug}/releases/latest"
        try:
            rel = _http_get_json(api_url, timeout=timeout)
        except Exception as err:
            raise ValueError(_format_network_error(err, slug)) from err
        tag = str(rel.get("tag_name") or "").strip()
        latest_ver = tag.lstrip("v")
        if not latest_ver:
            raise ValueError(f"GitHub Release ({slug}) 缺少有效版本号。")
        notes = str(rel.get("body") or "")
        pub_date = str(rel.get("published_at") or "")
        download_url = ""
        sha256 = ""
        arch_hint = "arm64" if platform_key == "windows-aarch64" else "x64"
        assets = rel.get("assets") or []
        for asset in assets:
            name = str(asset.get("name") or "").lower()
            if name.endswith(".zip") and "portable" in name and arch_hint in name:
                download_url = asset.get("browser_download_url") or ""
                break
        if not download_url:
            for asset in assets:
                name = str(asset.get("name") or "").lower()
                if name.endswith(".zip") and "portable" in name:
                    download_url = asset.get("browser_download_url") or ""
                    break
        for asset in assets:
            name = str(asset.get("name") or "").lower()
            if name.endswith(".exe") and arch_hint in name:
                installer_url = asset.get("browser_download_url") or ""
                break

    available = is_newer_version(latest_ver, __version__)
    return {
        "repo": slug,
        "platform": platform_key,
        "currentVersion": __version__,
        "latestVersion": latest_ver,
        "tag": tag,
        "updateAvailable": available,
        "notes": notes,
        "pubDate": pub_date,
        "downloadUrl": download_url,
        "installerUrl": installer_url,
        "sha256": sha256,
        "releaseUrl": f"{releases_url}/tag/{tag}" if tag else releases_url,
        "releasesUrl": releases_url,
        "source": source,
    }


def _sha256_file(path):
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().lower()


def _safe_extract_bundle(zip_path, target_root):
    """Extract only whitelisted Formula Editor files from a verified release ZIP."""
    target_root = Path(target_root).resolve()
    with ZipFile(zip_path) as archive:
        members = archive.infolist()
        if not members:
            raise ValueError("更新压缩包为空。")
        # Support optional single top-level wrapper folder inside ZIP
        names = [m.filename.replace("\\", "/") for m in members if m.filename]
        first_parts = {n.split("/", 1)[0] for n in names if "/" in n}
        strip_prefix = ""
        if len(first_parts) == 1:
            sole = next(iter(first_parts))
            if sole not in _ALLOWED_ROOT_DIRS and not any(n == sole for n in names if n in _ALLOWED_ROOT_FILES):
                strip_prefix = sole + "/"

        extracted = []
        with tempfile.TemporaryDirectory(dir=target_root.parent) as stage_dir:
            stage = Path(stage_dir)
            for item in members:
                raw_name = item.filename.replace("\\", "/")
                if strip_prefix and raw_name.startswith(strip_prefix):
                    rel = raw_name[len(strip_prefix):]
                else:
                    rel = raw_name
                rel = rel.lstrip("/")
                if not rel or rel.endswith("/"):
                    continue
                parts = Path(rel).parts
                if ".." in parts:
                    raise ValueError(f"更新包包含非法路径：{raw_name}")
                top = parts[0]
                if top not in _ALLOWED_ROOT_DIRS and rel not in _ALLOWED_ROOT_FILES:
                    continue
                dest = (stage / rel).resolve()
                if not str(dest).startswith(str(stage.resolve())):
                    raise ValueError(f"更新包路径越界：{raw_name}")
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.write_bytes(archive.read(item))
                extracted.append(rel)

            if not any(p.startswith("formula_editor/") for p in extracted):
                raise ValueError("更新包缺少 formula_editor 核心代码，已取消安装。")

            # Stage backup of formula_editor for rollback if any write fails
            backup = stage / "_backup_formula_editor"
            pkg_dir = target_root / "formula_editor"
            if pkg_dir.exists():
                shutil.copytree(pkg_dir, backup)
            try:
                for rel in extracted:
                    src = stage / rel
                    dst = target_root / rel
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(src, dst)
            except Exception:
                if backup.exists():
                    shutil.copytree(backup, pkg_dir, dirs_exist_ok=True)
                raise
    return extracted


def apply_update(repo=None, *, reload_ribbon=True, force=False, target_root=None,
                 download_url=None, expected_sha256=None, new_version=None):
    """Download, SHA-256 verify, and apply a GitHub Release update in place."""
    root = Path(target_root).resolve() if target_root else project_root()
    info = None
    if not download_url:
        info = check_update(repo)
        if not info["updateAvailable"] and not force:
            return {
                "updated": False,
                "previousVersion": __version__,
                "newVersion": info["latestVersion"],
                "message": f"当前已是最新版本 v{__version__}。",
                "ribbonReloaded": False,
            }
        download_url = info["downloadUrl"]
        expected_sha256 = expected_sha256 or info["sha256"]
        new_version = new_version or info["latestVersion"]

    if not download_url:
        raise ValueError("该 Release 未提供便携更新包（.zip），请前往 GitHub Releases 页面查看。")

    with tempfile.TemporaryDirectory() as tmp:
        bundle = Path(tmp) / "update.zip"
        if download_url.startswith(("http://", "https://")):
            req = urllib.request.Request(download_url, headers={"User-Agent": f"FormulaEditor/{__version__}"})
            try:
                with urllib.request.urlopen(req, timeout=60) as resp, open(bundle, "wb") as out:
                    shutil.copyfileobj(resp, out)
            except Exception as err:
                raise ValueError(f"下载更新包失败：{err}") from err
        else:
            src_path = Path(download_url)
            if not src_path.is_file():
                raise ValueError(f"找不到本地更新包：{download_url}")
            shutil.copy2(src_path, bundle)

        actual_sha = _sha256_file(bundle)
        if expected_sha256 and actual_sha != expected_sha256.strip().lower():
            raise ValueError(
                f"更新包 SHA-256 校验失败，已中止更新。（预期 {expected_sha256[:12]}…，实际 {actual_sha[:12]}…）"
            )

        updated_files = _safe_extract_bundle(bundle, root)

    ribbon_reloaded = False
    ribbon_note = ""
    if reload_ribbon and sys.platform == "win32":
        setup_script = root / "office-ribbon" / "setup.ps1"
        if setup_script.is_file():
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(setup_script), "-ReloadRunning"],
                cwd=str(root), capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=90,
            )
            if proc.returncode == 0:
                ribbon_reloaded = True
                ribbon_note = proc.stdout.strip()
            else:
                ribbon_note = (proc.stderr or proc.stdout).strip()

    return {
        "updated": True,
        "previousVersion": __version__,
        "newVersion": new_version or "latest",
        "sha256": actual_sha,
        "fileCount": len(updated_files),
        "ribbonReloaded": ribbon_reloaded,
        "ribbonNote": ribbon_note,
        "message": f"已更新至 v{new_version or 'latest'}（共更新 {len(updated_files)} 个文件）。重启编辑器或 Word/PPT 即可生效。",
    }
