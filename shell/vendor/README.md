# 外壳依赖的本地补丁

## `wry/`：wry 0.57.1 + 一处修复

- 来源：crates.io `wry 0.57.1`（与 Cargo.lock 相同），去掉了 `examples/`、`Cargo.lock`、`renovate.json`，其余原样。
- 唯一改动：`src/wkwebview/mod.rs` 的 `url_from_webview`。上游写的是 `webview.URL().unwrap()`，
  而 WKWebView 的 URL 在首次载入、临时导航中或网页进程刚终止时为 nil，外壳因此在 Mac 上启动时 SIGABRT
  （1.1.0 第二阶段 P0，栈：`url_from_webview` ← `tauri_runtime_wry::handle_user_message`）。改为返回错误。
  Tauri 2.12 自己装的页面载入包装与我们的 `on_page_load` 都经过这里（`url_from_webview(..).unwrap_or_default()`），
  所以只删外壳自己的回调不够。
- 另一处只影响编译提示：`src/lib.rs` 加 `#![allow(warnings)]`（路径依赖不像 crates.io 依赖那样被 cargo 压制警告，
  上游在 Linux 上有 8 条弃用/cfg 警告），不改行为。
- 接入：`shell/Cargo.toml` 的 `[patch.crates-io] wry = { path = "vendor/wry" }`。
- 核对：`shell/src/app.rs` 的 `app::tests::nil_webview_url_cannot_panic` 检查补丁已接入、`url_from_webview` 不再 unwrap、版本与 `VERIFIED_WRY` 一致、Cargo.lock 里的 wry 来自本地路径；
  `cargo tree -p wry` 应显示 `(…/shell/vendor/wry)`。
- **升级 tauri/wry 时**：先看上游 `url_from_webview` 是否已不再 unwrap（2026-11-04 核对时 crates.io 最新 0.57.1、
  GitHub `dev` 分支都还是 unwrap）。已修：删除 `shell/vendor/wry/`、`[patch.crates-io]` 与上述测试，再升级。
  未修：用新版本源码重做同一处改动，更新本说明与 `platform::VERIFIED_WRY`，并在 Mac 上重跑 `mac_runtime_hooks`。
