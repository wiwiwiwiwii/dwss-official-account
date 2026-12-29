//! 更新清单验签、版本号比较（含 `vX.Y.Z beta N`）与安装包完整性入口。

use std::{collections::HashMap, fs, path::Path};

use serde::Deserialize;

use crate::{cli::Platform, identity, payload_io, updater_format};

#[derive(Debug, Clone, PartialEq, Eq, PartialOrd, Ord)]
pub struct ParsedVersion {
    pub major: u32,
    pub minor: u32,
    pub patch: u32,
    /// `true` 为正式版，`false` 为 beta，使同号正式版严格高于 beta。
    pub is_stable: bool,
    pub beta_num: u32,
}

/// 解析 `v4.0.0 beta 1`、`v4.0.0-beta2`、`4.0.0` 等版本号，区分 `beta 1` 与 `beta 2`。
pub fn parse_version(raw: &str) -> Option<ParsedVersion> {
    let trimmed = raw.trim();
    let stripped = trimmed
        .strip_prefix('v')
        .or_else(|| trimmed.strip_prefix('V'))
        .unwrap_or(trimmed);
    let lower = stripped.to_ascii_lowercase();
    let (core, beta) = if let Some(idx) = lower.find("beta") {
        let core_part = stripped[..idx].trim_end_matches(|c: char| c == '-' || c == '_' || c.is_whitespace());
        let beta_part = stripped[idx + 4..].trim_start_matches(|c: char| c == '-' || c == '_' || c == '.' || c.is_whitespace());
        let num = if beta_part.is_empty() {
            0
        } else {
            beta_part.parse::<u32>().ok()?
        };
        (core_part, Some(num))
    } else {
        (stripped, None)
    };
    let mut parts = core.split('.');
    let major = parts.next()?.parse::<u32>().ok()?;
    let minor = parts.next().unwrap_or("0").parse::<u32>().ok()?;
    let patch = parts.next().unwrap_or("0").parse::<u32>().ok()?;
    if parts.next().is_some() {
        return None;
    }
    Some(ParsedVersion {
        major,
        minor,
        patch,
        is_stable: beta.is_none(),
        beta_num: beta.unwrap_or(0),
    })
}

#[derive(Debug, Clone, Deserialize, PartialEq, Eq)]
pub struct PlatformAsset {
    pub filename: String,
    pub url: String,
    pub sha256: String,
    pub size_bytes: u64,
}

#[derive(Debug, Clone, Deserialize, PartialEq, Eq)]
pub struct UpdateManifest {
    pub version: String,
    pub tag: String,
    #[serde(default)]
    pub notes: String,
    #[serde(default)]
    pub published_at: String,
    pub assets: HashMap<String, PlatformAsset>,
}

pub fn platform_asset_key(platform: Platform) -> Option<&'static str> {
    match platform {
        Platform::Mac => Some("macos-arm64"),
        Platform::Windows => Some("windows-x64"),
        Platform::Other => None,
    }
}

pub fn verify_manifest_signature(
    manifest_json: &[u8],
    signature_text: &str,
    pubkey_b64: &str,
) -> Result<UpdateManifest, String> {
    let public_key = minisign_verify::PublicKey::from_base64(pubkey_b64)
        .map_err(|err| format!("更新公钥无效：{err}"))?;
    let signature = minisign_verify::Signature::decode(signature_text)
        .map_err(|err| format!("更新签名格式无效：{err}"))?;
    public_key
        .verify(manifest_json, &signature, false)
        .map_err(|err| format!("更新清单 Ed25519 验签失败：{err}"))?;
    serde_json::from_slice(manifest_json).map_err(|err| format!("更新清单 JSON 无效：{err}"))
}

pub fn select_and_check_asset<'a>(
    manifest: &'a UpdateManifest,
    current_version: &str,
    expected_tag: &str,
    platform: Platform,
) -> Result<&'a PlatformAsset, String> {
    if manifest.version.trim() != manifest.tag.trim() {
        return Err(format!("清单版本 {} 与 tag {} 不一致。", manifest.version, manifest.tag));
    }
    let expected = expected_tag.trim();
    if expected.is_empty() {
        return Err("缺少预期的发布版本号（expected_tag）。".into());
    }
    if manifest.tag.trim() != expected {
        return Err(format!("清单 tag {} 与预期 {} 不一致。", manifest.tag, expected));
    }
    let current = parse_version(current_version).ok_or("当前版本号无法解析。")?;
    let next = parse_version(&manifest.version).ok_or("更新清单版本号无法解析。")?;
    if next <= current {
        return Err(format!("目标版本 {} 不高于当前版本 {current_version}。", manifest.version));
    }
    let key = platform_asset_key(platform).ok_or("当前平台不支持自动更新。")?;
    let asset = manifest
        .assets
        .get(key)
        .ok_or_else(|| format!("更新清单缺少 {key} 平台安装包。"))?;
    let expected_prefix = format!("https://github.com/{}/releases/download/", identity::GITHUB_REPO);
    if !asset.url.starts_with(&expected_prefix) {
        return Err("安装包下载地址不在受信任仓库域名下。".into());
    }
    if !asset.filename.is_ascii() || asset.filename.contains(['/', '\\']) || asset.filename.is_empty() {
        return Err("安装包文件名必须为安全 ASCII 名称。".into());
    }
    Ok(asset)
}

pub fn verify_artifact(
    artifact: &Path,
    asset: &PlatformAsset,
    platform: Platform,
    expected_version: &str,
) -> Result<(), String> {
    let meta = fs::metadata(artifact).map_err(|e| format!("无法读取待更新安装包：{e}"))?;
    if !meta.is_file() || meta.len() != asset.size_bytes {
        return Err(format!(
            "安装包体积不匹配（实际 {} 字节，预期 {} 字节）。",
            meta.len(),
            asset.size_bytes
        ));
    }
    let actual_sha = payload_io::sha256_file(artifact).map_err(|e| format!("计算安装包哈希失败：{e}"))?;
    if !actual_sha.eq_ignore_ascii_case(&asset.sha256) {
        return Err("安装包 SHA-256 校验失败。".into());
    }
    match platform {
        Platform::Mac => updater_format::verify_macos_zip(artifact, expected_version),
        Platform::Windows => updater_format::verify_windows_exe(artifact, expected_version),
        Platform::Other => Err("当前平台不支持安装包校验。".into()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn compares_beta_and_stable_versions_accurately() {
        let b1 = parse_version("v4.0.0 beta 1").unwrap();
        let b2 = parse_version("v4.0.0 beta 2").unwrap();
        let s0 = parse_version("v4.0.0").unwrap();
        let s1 = parse_version("v4.0.1").unwrap();
        assert!(b1 < b2);
        assert!(b2 < s0);
        assert!(s0 < s1);
        assert_eq!(parse_version("v4.0.0-beta2"), Some(b2));
        assert!(parse_version("invalid").is_none());
    }

    #[test]
    fn rejects_empty_expected_tag() {
        let mut assets = HashMap::new();
        assets.insert(
            "macos-arm64".into(),
            PlatformAsset {
                filename: "app.zip".into(),
                url: format!("https://github.com/{}/releases/download/v4.1.0/app.zip", identity::GITHUB_REPO),
                sha256: "0".repeat(64),
                size_bytes: 10,
            },
        );
        let manifest = UpdateManifest {
            version: "v4.1.0".into(),
            tag: "v4.1.0".into(),
            notes: String::new(),
            published_at: String::new(),
            assets,
        };
        assert!(select_and_check_asset(&manifest, "v4.0.0 beta 1", "", Platform::Mac).is_err());
        assert!(select_and_check_asset(&manifest, "v4.0.0 beta 1", "   ", Platform::Mac).is_err());
        assert!(select_and_check_asset(&manifest, "v4.0.0 beta 1", "v4.1.0", Platform::Mac).is_ok());
    }
}
