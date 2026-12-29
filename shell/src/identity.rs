//! 应用身份、版本标记与更新公钥常量。

pub const APP_ID: &str = "local.dwss.report-to-wechat";
pub const APP_DISPLAY_NAME: &str = "报告转公众号";
pub const APP_PRODUCT_NAME: &str = "ReportToWeChat";
pub const GITHUB_REPO: &str = "wiwiwiwiwii/dwss-official-account";
pub const RELEASE_PAGE_URL: &str = "https://github.com/wiwiwiwiwii/dwss-official-account/releases/latest";

pub const WINDOWS_AUMID: &str = "Dwss.ReportToWeChat.Desktop";
pub const WINDOWS_INSTANCE_MUTEX: &str = r"Local\Dwss.ReportToWeChat.Desktop";
pub const WINDOWS_ACTIVATE_EVENT: &str = r"Local\Dwss.ReportToWeChat.Activate";
pub const WINDOWS_PREPARATION_MUTEX: &str = r"Local\Dwss.ReportToWeChat.RuntimePreparation";

pub const WINDOW_STATE_FILE: &str = "window.json";
pub const WEBVIEW2_DATA_SUBDIR: &str = "webview";

pub const PAYLOAD_MAGIC: &[u8; 8] = b"R2WX0001";
pub const PAYLOAD_FOOTER_SIZE: usize = 88;

pub const VERSION: &str = env!("R2WX_VERSION");
pub const VERSION_DISPLAY: &str = env!("R2WX_VERSION_DISPLAY");

#[used]
pub static VERSION_MARKER: &str = concat!("R2WX_SHELL_VERSION=", env!("R2WX_VERSION"), "\0");

/// 返回版本标记前缀字节，直接切片引用 `VERSION_MARKER` 首部，避免在二进制 `.rodata` 生成额外无终结符前缀字面量。
pub fn version_marker_prefix() -> &'static [u8] {
    const PREFIX_LEN: usize = "R2WX_SHELL_VERSION=".len();
    &VERSION_MARKER.as_bytes()[..PREFIX_LEN]
}

/// 编译期注入的 Ed25519 minisign 公钥（生产构建由 `R2WX_UPDATER_PUBKEY` 注入）。
pub const UPDATER_PUBKEY_B64: &str = env!("R2WX_EMBEDDED_UPDATER_PUBKEY");

#[used]
pub static UPDATER_PUBKEY_MARKER: &str = concat!("R2WX_UPDATER_PUBKEY=", env!("R2WX_EMBEDDED_UPDATER_PUBKEY"), "\0");

pub fn updater_public_key() -> Result<minisign_verify::PublicKey, String> {
    minisign_verify::PublicKey::from_base64(UPDATER_PUBKEY_B64)
        .map_err(|err| format!("内置更新公钥无效：{err}"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn frozen_constants_match_contract() {
        assert_eq!(APP_ID, "local.dwss.report-to-wechat");
        assert_eq!(GITHUB_REPO, "wiwiwiwiwii/dwss-official-account");
        assert_eq!(PAYLOAD_MAGIC, b"R2WX0001");
        assert_eq!(PAYLOAD_FOOTER_SIZE, 8 + 8 + 8 + 32 + 32);
        assert_eq!(version_marker_prefix(), b"R2WX_SHELL_VERSION=");
        assert_eq!(VERSION_MARKER, format!("R2WX_SHELL_VERSION={VERSION}\0"));
    }

    #[test]
    fn tauri_config_matches_identity() {
        let config: serde_json::Value =
            serde_json::from_str(include_str!("../tauri.conf.json")).unwrap();
        assert_eq!(config["identifier"], APP_ID);
        assert_eq!(config["productName"], APP_PRODUCT_NAME);
        assert_eq!(config["bundle"]["active"], false);
        assert_eq!(config["app"]["withGlobalTauri"], false);
        assert_eq!(config["plugins"], serde_json::json!({}));
    }

    #[test]
    fn embedded_updater_pubkey_is_valid_minisign_key() {
        let key = updater_public_key();
        assert!(key.is_ok(), "invalid embedded minisign key: {:?}", key.err());
    }
}
