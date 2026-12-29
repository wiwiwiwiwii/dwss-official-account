//! 非 macOS / Windows 平台占位实现。

use super::Reply;

pub fn before_launch() {}

pub fn alert(_window: &tauri::WebviewWindow, _title: &str, _message: &str, reply: Reply<()>) {
    reply(());
}

pub fn confirm(
    _window: &tauri::WebviewWindow,
    _title: &str,
    _message: &str,
    _confirm_label: &str,
    reply: Reply<bool>,
) {
    reply(false);
}

pub fn open_url(_url: &str) -> bool {
    false
}
