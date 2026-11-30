//! GitHub Releases architecture-aware update checker and SHA-256 verified self-updater.
use crate::styles::app_data_dir;
use regex::Regex;
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use std::fs::File;
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use zip::ZipArchive;

pub const APP_VERSION: &str = env!("CARGO_PKG_VERSION");
pub const DEFAULT_GITHUB_REPO: &str = "shu-huangjunjie/formula-editor";

#[derive(Debug, Clone, Serialize)]
pub struct UpdateCheckResult {
    pub repo: String,
    pub platform: String,
    #[serde(rename = "currentVersion")]
    pub current_version: String,
    #[serde(rename = "latestVersion")]
    pub latest_version: String,
    pub tag: String,
    #[serde(rename = "updateAvailable")]
    pub update_available: bool,
    pub notes: String,
    #[serde(rename = "pubDate")]
    pub pub_date: String,
    #[serde(rename = "downloadUrl")]
    pub download_url: String,
    #[serde(rename = "installerUrl")]
    pub installer_url: String,
    pub sha256: String,
    #[serde(rename = "releaseUrl")]
    pub release_url: String,
    #[serde(rename = "releasesUrl")]
    pub releases_url: String,
    pub source: String,
}

#[derive(Debug, Clone, Serialize)]
pub struct UpdateApplyResult {
    pub updated: bool,
    #[serde(rename = "previousVersion")]
    pub previous_version: String,
    #[serde(rename = "newVersion")]
    pub new_version: String,
    pub sha256: String,
    #[serde(rename = "fileCount")]
    pub file_count: usize,
    #[serde(rename = "ribbonReloaded")]
    pub ribbon_reloaded: bool,
    pub message: String,
}

#[derive(Deserialize)]
struct UpdaterConfig {
    repo: String,
}

pub fn current_platform_key() -> &'static str {
    let arch = std::env::var("PROCESSOR_ARCHITEW6432")
        .or_else(|_| std::env::var("PROCESSOR_ARCHITECTURE"))
        .unwrap_or_default()
        .to_ascii_lowercase();
    if cfg!(target_arch = "aarch64") || arch.contains("arm64") || arch.contains("aarch64") {
        "windows-aarch64"
    } else {
        "windows-x86_64"
    }
}

pub fn updater_config_path() -> PathBuf {
    app_data_dir().join("updater.json")
}

pub fn get_update_repo(explicit: Option<&str>) -> Result<String, String> {
    let repo = if let Some(r) = explicit.map(str::trim).filter(|s| !s.is_empty()) {
        r.to_string()
    } else if let Ok(env_r) = std::env::var("FORMULA_UPDATE_REPO") {
        if !env_r.trim().is_empty() {
            env_r.trim().to_string()
        } else {
            load_saved_repo()
        }
    } else {
        load_saved_repo()
    };
    let re = Regex::new(r"^[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+$").unwrap();
    if !re.is_match(&repo) {
        return Err("GitHub 仓库格式应为 owner/repo（例如 shu-huangjunjie/formula-editor）。".into());
    }
    Ok(repo)
}

fn load_saved_repo() -> String {
    let cfg = updater_config_path();
    if let Ok(raw) = std::fs::read_to_string(&cfg) {
        if let Ok(parsed) = serde_json::from_str::<UpdaterConfig>(&raw) {
            if !parsed.repo.trim().is_empty() {
                return parsed.repo.trim().to_string();
            }
        }
    }
    DEFAULT_GITHUB_REPO.to_string()
}

pub fn save_update_repo(repo: &str) -> Result<String, String> {
    let clean = get_update_repo(Some(repo))?;
    let cfg = updater_config_path();
    let json = serde_json::json!({ "repo": clean });
    std::fs::write(&cfg, serde_json::to_string_pretty(&json).unwrap())
        .map_err(|e| format!("保存仓库配置失败：{e}"))?;
    Ok(clean)
}

pub fn parse_semver(version: &str) -> Result<(u64, u64, u64, u8, String), String> {
    let re = Regex::new(r"^v?(\d+)\.(\d+)\.(\d+)(?:-([0-9A-Za-z.-]+))?$").unwrap();
    let caps = re
        .captures(version.trim())
        .ok_or_else(|| format!("无法解析版本号：{version}"))?;
    let major: u64 = caps[1].parse().map_err(|_| "无效主版本号")?;
    let minor: u64 = caps[2].parse().map_err(|_| "无效次版本号")?;
    let patch: u64 = caps[3].parse().map_err(|_| "无效修订号")?;
    let pre = caps.get(4).map(|m| m.as_str().to_string()).unwrap_or_default();
    let is_final = if pre.is_empty() { 1 } else { 0 };
    Ok((major, minor, patch, is_final, pre))
}

pub fn is_newer_version(remote: &str, local: &str) -> Result<bool, String> {
    Ok(parse_semver(remote)? > parse_semver(local)?)
}

pub fn check_update(repo: Option<&str>) -> Result<UpdateCheckResult, String> {
    let slug = get_update_repo(repo)?;
    let platform = current_platform_key().to_string();
    let latest_url = format!("https://github.com/{slug}/releases/latest/download/latest.json");
    let releases_url = format!("https://github.com/{slug}/releases");

    let agent = ureq::AgentBuilder::new()
        .timeout(std::time::Duration::from_secs(15))
        .build();

    let manifest_opt: Option<serde_json::Value> = match agent
        .get(&latest_url)
        .set("User-Agent", &format!("FormulaEditor/{APP_VERSION}"))
        .set("Accept", "application/json")
        .call()
    {
        Ok(resp) => Some(resp.into_json().map_err(|e| format!("解析 latest.json 失败：{e}"))?),
        Err(ureq::Error::Status(404, _)) => None,
        Err(e) => return Err(format!("无法连接 GitHub 更新服务器：{e}")),
    };

    let (latest_ver, tag, notes, pub_date, download_url, installer_url, sha256, source) =
        if let Some(m) = manifest_opt {
            let ver = m.get("version").and_then(|v| v.as_str()).unwrap_or("").trim_start_matches('v').trim().to_string();
            if ver.is_empty() {
                return Err("latest.json 缺少 version 字段。".into());
            }
            let tag = m.get("tag").and_then(|v| v.as_str()).map(String::from).unwrap_or_else(|| format!("v{ver}"));
            let notes = m.get("notes").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let pub_date = m.get("pub_date").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let mut d_url = String::new();
            let mut i_url = String::new();
            let mut sha = String::new();
            if let Some(plats) = m.get("platforms").and_then(|v| v.as_object()) {
                for key in [platform.as_str(), "windows-portable", "windows-x86_64", "windows-aarch64"] {
                    if let Some(entry) = plats.get(key).and_then(|v| v.as_object()) {
                        if let Some(u) = entry.get("url").and_then(|v| v.as_str()) {
                            d_url = u.to_string();
                            sha = entry.get("sha256").and_then(|v| v.as_str()).unwrap_or("").trim().to_ascii_lowercase();
                            i_url = entry.get("installerUrl").and_then(|v| v.as_str()).unwrap_or("").to_string();
                            break;
                        }
                    }
                }
            }
            if d_url.is_empty() {
                d_url = m.get("url").and_then(|v| v.as_str()).unwrap_or("").to_string();
                sha = m.get("sha256").and_then(|v| v.as_str()).unwrap_or("").trim().to_ascii_lowercase();
            }
            (ver, tag, notes, pub_date, d_url, i_url, sha, "latest.json".to_string())
        } else {
            let api_url = format!("https://api.github.com/repos/{slug}/releases/latest");
            let resp = agent
                .get(&api_url)
                .set("User-Agent", &format!("FormulaEditor/{APP_VERSION}"))
                .set("Accept", "application/vnd.github+json")
                .call()
                .map_err(|e| format!("查询 GitHub Release 失败：{e}"))?;
            let rel: serde_json::Value = resp.into_json().map_err(|e| e.to_string())?;
            let tag = rel.get("tag_name").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let ver = tag.trim_start_matches('v').to_string();
            let notes = rel.get("body").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let pub_date = rel.get("published_at").and_then(|v| v.as_str()).unwrap_or("").to_string();
            let arch_hint = if platform == "windows-aarch64" { "arm64" } else { "x64" };
            let mut d_url = String::new();
            let mut i_url = String::new();
            if let Some(assets) = rel.get("assets").and_then(|v| v.as_array()) {
                for a in assets {
                    let name = a.get("name").and_then(|v| v.as_str()).unwrap_or("").to_ascii_lowercase();
                    let url = a.get("browser_download_url").and_then(|v| v.as_str()).unwrap_or("");
                    if name.ends_with(".zip") && name.contains("portable") && name.contains(arch_hint) {
                        d_url = url.to_string();
                    } else if name.ends_with(".exe") && name.contains(arch_hint) {
                        i_url = url.to_string();
                    }
                }
            }
            (ver, tag, notes, pub_date, d_url, i_url, String::new(), "github-api".to_string())
        };

    let available = is_newer_version(&latest_ver, APP_VERSION).unwrap_or(false);
    Ok(UpdateCheckResult {
        repo: slug,
        platform,
        current_version: APP_VERSION.to_string(),
        latest_version: latest_ver,
        release_url: if tag.is_empty() { releases_url.clone() } else { format!("{releases_url}/tag/{tag}") },
        releases_url,
        tag,
        update_available: available,
        notes,
        pub_date,
        download_url,
        installer_url,
        sha256,
        source,
    })
}

pub fn sha256_file(path: &Path) -> Result<String, String> {
    let mut f = File::open(path).map_err(|e| e.to_string())?;
    let mut hasher = Sha256::new();
    let mut buf = [0u8; 65536];
    loop {
        let n = f.read(&mut buf).map_err(|e| e.to_string())?;
        if n == 0 {
            break;
        }
        hasher.update(&buf[..n]);
    }
    Ok(hex::encode(hasher.finalize()))
}

pub fn apply_update(
    repo: Option<&str>,
    reload_ribbon: bool,
    force: bool,
    target_root: Option<&Path>,
) -> Result<UpdateApplyResult, String> {
    let info = check_update(repo)?;
    if !info.update_available && !force {
        return Ok(UpdateApplyResult {
            updated: false,
            previous_version: APP_VERSION.to_string(),
            new_version: info.latest_version,
            sha256: info.sha256,
            file_count: 0,
            ribbon_reloaded: false,
            message: format!("当前已是最新版本 v{APP_VERSION}。"),
        });
    }
    if info.download_url.is_empty() {
        return Err("该 Release 未提供对应架构的便携更新包。".into());
    }

    let install_dir = match target_root {
        Some(p) => p.to_path_buf(),
        None => std::env::current_exe()
            .ok()
            .and_then(|p| p.parent().map(Path::to_path_buf))
            .unwrap_or_else(|| PathBuf::from(".")),
    };

    let tmp_dir = tempfile::tempdir().map_err(|e| e.to_string())?;
    let zip_path = tmp_dir.path().join("update.zip");
    let resp = ureq::get(&info.download_url)
        .set("User-Agent", &format!("FormulaEditor/{APP_VERSION}"))
        .call()
        .map_err(|e| format!("下载更新包失败：{e}"))?;
    {
        let mut out = File::create(&zip_path).map_err(|e| e.to_string())?;
        std::io::copy(&mut resp.into_reader(), &mut out).map_err(|e| e.to_string())?;
    }

    let actual_sha = sha256_file(&zip_path)?;
    if !info.sha256.is_empty() && actual_sha != info.sha256 {
        return Err(format!("SHA-256 校验失败：期望 {}，实际 {}。", info.sha256, actual_sha));
    }

    let archive_file = File::open(&zip_path).map_err(|e| e.to_string())?;
    let mut zip = ZipArchive::new(archive_file).map_err(|e| format!("更新包损坏：{e}"))?;
    let mut count = 0usize;
    for i in 0..zip.len() {
        let mut item = zip.by_index(i).map_err(|e| e.to_string())?;
        let name = item.name().replace('\\', "/");
        if name.ends_with('/') || name.contains("..") || name.starts_with('/') {
            continue;
        }
        let dest = install_dir.join(&name);
        if let Some(parent) = dest.parent() {
            std::fs::create_dir_all(parent).map_err(|e| e.to_string())?;
        }
        let mut bytes = Vec::new();
        item.read_to_end(&mut bytes).map_err(|e| e.to_string())?;
        // Windows allows renaming a currently running .exe before writing the new one!
        if dest.extension().and_then(|s| s.to_str()).map(|s| s.eq_ignore_ascii_case("exe")).unwrap_or(false)
            && dest.exists()
        {
            let old = dest.with_extension("exe.old");
            let _ = std::fs::remove_file(&old);
            let _ = std::fs::rename(&dest, &old);
        }
        let mut out = File::create(&dest).map_err(|e| format!("写入 {} 失败：{e}", dest.display()))?;
        out.write_all(&bytes).map_err(|e| e.to_string())?;
        count += 1;
    }

    let mut ribbon_reloaded = false;
    if reload_ribbon {
        let setup_ps1 = install_dir.join("office-ribbon").join("setup.ps1");
        if setup_ps1.is_file() {
            if let Ok(status) = std::process::Command::new("powershell")
                .args(["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", setup_ps1.to_str().unwrap_or(""), "-ReloadRunning"])
                .status()
            {
                ribbon_reloaded = status.success();
            }
        }
    }

    Ok(UpdateApplyResult {
        updated: true,
        previous_version: APP_VERSION.to_string(),
        new_version: info.latest_version.clone(),
        sha256: actual_sha,
        file_count: count,
        ribbon_reloaded,
        message: format!("已更新至 v{}（共更新 {} 个文件）。重启编辑器或 Word/PPT 即可生效。", info.latest_version, count),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_semver_ordering() {
        assert!(is_newer_version("0.3.1", "0.3.0").unwrap());
        assert!(is_newer_version("v1.0.0", "0.9.9").unwrap());
        assert!(!is_newer_version("0.3.0", "0.3.0").unwrap());
        assert!(is_newer_version("0.3.0", "0.3.0-beta.1").unwrap());
    }
}
