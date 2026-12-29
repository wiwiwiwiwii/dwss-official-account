//! 跨平台应用目录布局（与 `docs/contracts-v4.md` 与 Python 端逐项对齐）。

use std::path::{Path, PathBuf};

use crate::{cli::Platform, identity};

const APP_DIR_NAME: &str = "报告转公众号";

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Layout {
    pub data: PathBuf,
    pub cache: PathBuf,
    pub logs: PathBuf,
    pub runtime: PathBuf,
    pub window_state: PathBuf,
}

pub fn home_dir() -> PathBuf {
    std::env::var_os("HOME")
        .or_else(|| std::env::var_os("USERPROFILE"))
        .map(PathBuf::from)
        .unwrap_or_else(std::env::temp_dir)
}

pub fn shell_log_name(platform: Platform) -> &'static str {
    match platform {
        Platform::Mac => "native.log",
        Platform::Windows | Platform::Other => "shell.log",
    }
}

pub fn backend_log_name() -> &'static str {
    "backend.log"
}

pub fn compute(
    platform: Platform,
    home: &Path,
    appdata: Option<&Path>,
    local_appdata: Option<&Path>,
) -> Layout {
    match platform {
        Platform::Mac => {
            let data = home.join("Library").join("Application Support").join(APP_DIR_NAME);
            let cache = home.join("Library").join("Caches").join(APP_DIR_NAME);
            let logs = data.join("logs");
            let runtime = cache.join("runtime");
            let window_state = data.join(identity::WINDOW_STATE_FILE);
            Layout { data, cache, logs, runtime, window_state }
        }
        Platform::Windows => {
            let fallback = home.join("AppData");
            let roaming = appdata.map(Path::to_path_buf).unwrap_or_else(|| fallback.join("Roaming"));
            let local = local_appdata.map(Path::to_path_buf).unwrap_or_else(|| fallback.join("Local"));
            let data = roaming.join(APP_DIR_NAME);
            let local_app = local.join(APP_DIR_NAME);
            let logs = local_app.join("logs");
            let runtime = local_app.join("runtime");
            let window_state = local_app.join(identity::WINDOW_STATE_FILE);
            Layout { data, cache: local_app, logs, runtime, window_state }
        }
        Platform::Other => {
            let base = home.join(".local").join("share").join(APP_DIR_NAME);
            let cache = home.join(".cache").join(APP_DIR_NAME);
            let logs = base.join("logs");
            let runtime = cache.join("runtime");
            let window_state = base.join(identity::WINDOW_STATE_FILE);
            Layout { data: base, cache, logs, runtime, window_state }
        }
    }
}

pub fn current_layout() -> Layout {
    let home = home_dir();
    let appdata = std::env::var_os("APPDATA").map(PathBuf::from);
    let local = std::env::var_os("LOCALAPPDATA").map(PathBuf::from);
    compute(Platform::current(), &home, appdata.as_deref(), local.as_deref())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn mac_layout_matches_contract() {
        let layout = compute(Platform::Mac, Path::new("/Users/alice"), None, None);
        assert_eq!(layout.data, PathBuf::from("/Users/alice/Library/Application Support/报告转公众号"));
        assert_eq!(layout.window_state, layout.data.join("window.json"));
        assert_eq!(layout.logs, PathBuf::from("/Users/alice/Library/Application Support/报告转公众号/logs"));
        assert_eq!(layout.runtime, PathBuf::from("/Users/alice/Library/Caches/报告转公众号/runtime"));
    }

    #[test]
    fn windows_layout_separates_roaming_and_local() {
        let layout = compute(
            Platform::Windows,
            Path::new("C:/Users/alice"),
            Some(Path::new("C:/Users/alice/AppData/Roaming")),
            Some(Path::new("C:/Users/alice/AppData/Local")),
        );
        assert_eq!(layout.data, PathBuf::from("C:/Users/alice/AppData/Roaming/报告转公众号"));
        assert_eq!(layout.cache, PathBuf::from("C:/Users/alice/AppData/Local/报告转公众号"));
        assert_eq!(layout.window_state, PathBuf::from("C:/Users/alice/AppData/Local/报告转公众号/window.json"));
        assert_eq!(layout.logs, PathBuf::from("C:/Users/alice/AppData/Local/报告转公众号/logs"));
        assert_eq!(layout.runtime, PathBuf::from("C:/Users/alice/AppData/Local/报告转公众号/runtime"));
    }
}
