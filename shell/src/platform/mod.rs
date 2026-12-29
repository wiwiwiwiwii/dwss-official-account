//! 平台适配层：macOS、Windows 与占位实现。

#[cfg(target_os = "macos")]
mod mac;
#[cfg(target_os = "macos")]
pub use mac::*;

#[cfg(windows)]
mod windows;
#[cfg(windows)]
pub use self::windows::*;

#[cfg(not(any(target_os = "macos", windows)))]
mod other;
#[cfg(not(any(target_os = "macos", windows)))]
pub use other::*;

pub type Reply<T> = Box<dyn FnOnce(T) + Send + 'static>;

pub fn open_external(url: &str) -> bool {
    let lower = url.to_ascii_lowercase();
    (lower.starts_with("http://") || lower.starts_with("https://") || lower.starts_with("mailto:")) && open_url(url)
}

pub const VERIFIED_TAO: &str = "0.37.2";
pub const VERIFIED_WRY: &str = "0.57.1";

#[cfg(test)]
mod tests {
    use super::*;

    fn locked_version(lock: &str, name: &str) -> Option<String> {
        let marker = format!("name = \"{name}\"\nversion = \"");
        let start = lock.find(&marker)? + marker.len();
        Some(lock[start..].split('"').next()?.to_string())
    }

    #[test]
    fn runtime_patches_match_locked_versions_and_vendor_wry() {
        let lock = std::fs::read_to_string(concat!(env!("CARGO_MANIFEST_DIR"), "/Cargo.lock")).unwrap();
        assert_eq!(locked_version(&lock, "tao").as_deref(), Some(VERIFIED_TAO));
        assert_eq!(locked_version(&lock, "wry").as_deref(), Some(VERIFIED_WRY));
        let wk = include_str!("../../vendor/wry/src/wkwebview/mod.rs");
        let fn_body = wk.split("pub fn url_from_webview").nth(1).unwrap().split("\n}\n").next().unwrap();
        assert!(!fn_body.contains(".unwrap()"), "vendored wry url_from_webview must not unwrap nil URL");
    }
}
