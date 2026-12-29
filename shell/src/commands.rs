//! Tauri 2 IPC 命令与运行时动态最小权限授权。

use std::{
    path::{Path, PathBuf},
    process::{Child, Command, Stdio},
    sync::{
        atomic::{AtomicBool, Ordering},
        Arc,
    },
    time::{Duration, Instant},
};

use tauri::{ipc::CapabilityBuilder, AppHandle, Manager, State};

use crate::{
    cli::Platform,
    clipboard,
    identity,
    lifecycle::{Shell, Shown, MAIN_WINDOW, REBUILT_WINDOW},
    platform,
    updater::{self, ApplyOutcome, ApplyUpdateRequest, LaunchedProcess, UpdateHost},
    updater_verify::PlatformAsset,
};

pub fn kernel_capability_pattern(port: u16) -> String {
    if port == 80 {
        "http://127.0.0.1/*".into()
    } else {
        format!("http://127.0.0.1:{port}/*")
    }
}

pub fn grant_backend_capability(app: &AppHandle, port: u16) -> Result<(), String> {
    let capability = CapabilityBuilder::new("kernel-page")
        .remote(kernel_capability_pattern(port))
        .local(false)
        .window(MAIN_WINDOW)
        .window(REBUILT_WINDOW)
        .permission("allow-copy-rich-html")
        .permission("allow-open-external")
        .permission("allow-apply-update");
    app.add_capability(capability).map_err(|e| e.to_string())
}

fn verify_caller(shell: &Shell, webview: &tauri::Webview, expected: Shown) -> Result<(), String> {
    if webview.label() != shell.current_window_label() || shell.current_shown() != expected {
        return Err("无效的调用上下文。".into());
    }
    Ok(())
}

pub fn current_installation_target() -> Result<PathBuf, String> {
    #[cfg(target_os = "macos")]
    {
        platform::bundle_root().ok_or_else(|| "开发模式未在 .app 包内运行，无法原地更新。".into())
    }
    #[cfg(windows)]
    {
        std::env::current_exe().map_err(|e| format!("无法获取当前 EXE 路径：{e}"))
    }
    #[cfg(not(any(target_os = "macos", windows)))]
    {
        Err("当前平台不支持自动更新。".into())
    }
}

#[tauri::command]
pub fn retry_connection(shell: State<'_, Arc<Shell>>, webview: tauri::Webview) -> Result<(), String> {
    verify_caller(&shell, &webview, Shown::Status)?;
    shell.mark_repair_next();
    shell.inner().start_backend();
    Ok(())
}

#[tauri::command]
pub async fn copy_rich_html(
    shell: State<'_, Arc<Shell>>,
    webview: tauri::Webview,
    request: tauri::ipc::Request<'_>,
) -> Result<(), String> {
    verify_caller(&shell, &webview, Shown::Backend)?;
    let raw = match request.body() {
        tauri::ipc::InvokeBody::Raw(raw) => raw.clone(),
        tauri::ipc::InvokeBody::Json(_) => return Err("copy_rich_html 需要原始二进制载荷。".into()),
    };
    #[cfg(windows)]
    let hwnd_raw = shell.window().and_then(|w| w.hwnd().ok()).map(|h| h.0 as isize);
    #[cfg(not(windows))]
    let hwnd_raw = None;
    let seq = clipboard::next_write_seq();
    tauri::async_runtime::spawn_blocking(move || {
        clipboard::write_raw_payload_sequenced(seq, &raw, hwnd_raw)
    })
    .await
    .map_err(|e| format!("剪贴板写入任务异常中止：{e}"))?
}

#[tauri::command]
pub fn open_external(
    shell: State<'_, Arc<Shell>>,
    webview: tauri::Webview,
    url: String,
) -> Result<(), String> {
    verify_caller(&shell, &webview, Shown::Backend)?;
    let lower = url.to_ascii_lowercase();
    if !lower.starts_with("https://") {
        return Err("仅允许打开 https:// 外部链接。".into());
    }
    if !platform::open_external(&url) {
        return Err("无法打开外部链接。".into());
    }
    Ok(())
}

#[tauri::command(rename_all = "snake_case")]
pub async fn apply_update(
    shell: State<'_, Arc<Shell>>,
    webview: tauri::Webview,
    staged_artifact_path: String,
    manifest_json: String,
    signature_text: String,
    expected_tag: Option<String>,
) -> Result<String, String> {
    verify_caller(&shell, &webview, Shown::Backend)?;
    let req = ApplyUpdateRequest {
        staged_artifact_path,
        manifest_json,
        signature_text,
        expected_tag: expected_tag.unwrap_or_default(),
    };
    let shell_arc = shell.inner().clone();
    tauri::async_runtime::spawn_blocking(move || run_apply_update(shell_arc, &req))
        .await
        .map_err(|e| format!("更新任务异常中止：{e}"))?
}

fn run_apply_update(shell_arc: Arc<Shell>, req: &ApplyUpdateRequest) -> Result<String, String> {
    let mut guard = shell_arc.begin_update()?;
    let host = LiveUpdateHost {
        shell: shell_arc.clone(),
        rollback_launched: AtomicBool::new(false),
    };
    match updater::apply_update(req, &host) {
        Ok(ApplyOutcome::Updated) => {
            guard.commit_exit();
            std::thread::spawn(move || shell_arc.finish_exit_now());
            Ok("updated".into())
        }
        Ok(ApplyOutcome::FallbackToReleasePage(reason)) => {
            shell_arc.log.log(format!("自动更新回退至 Release 页：{reason}"));
            let _ = platform::open_external(identity::RELEASE_PAGE_URL);
            Ok("fallback".into())
        }
        Err(err) => {
            if host.rollback_launched.load(Ordering::SeqCst) {
                guard.commit_exit();
                std::thread::spawn(move || {
                    std::thread::sleep(Duration::from_millis(300));
                    shell_arc.finish_exit_now();
                });
            }
            Err(err)
        }
    }
}

struct ChildHandle(Child);

impl LaunchedProcess for ChildHandle {
    fn try_exited(&mut self) -> Option<i32> {
        self.0.try_wait().ok().flatten().map(|s| s.code().unwrap_or(1))
    }

    fn terminate_and_wait(&mut self, timeout: Duration) -> Result<(), String> {
        if self.0.try_wait().map_err(|e| format!("查询新进程状态失败：{e}"))?.is_some() {
            return Ok(());
        }
        if let Err(err) = self.0.kill() {
            if self.0.try_wait().ok().flatten().is_some() {
                return Ok(());
            }
            return Err(format!("结束超时新进程失败：{err}"));
        }
        let deadline = Instant::now() + timeout;
        while Instant::now() < deadline {
            if self.0.try_wait().map_err(|e| format!("等待新进程退出失败：{e}"))?.is_some() {
                return Ok(());
            }
            std::thread::sleep(Duration::from_millis(50));
        }
        Err("等待超时新进程退出超时。".into())
    }
}

struct LiveUpdateHost {
    shell: Arc<Shell>,
    rollback_launched: AtomicBool,
}

impl UpdateHost for LiveUpdateHost {
    fn pubkey_b64(&self) -> &str {
        identity::UPDATER_PUBKEY_B64
    }

    fn current_version(&self) -> &str {
        identity::VERSION
    }

    fn platform(&self) -> Platform {
        Platform::current()
    }

    fn current_target(&self) -> Result<PathBuf, String> {
        current_installation_target()
    }

    fn check_writable_target(&self, target: &Path) -> Result<(), String> {
        #[cfg(target_os = "macos")]
        if platform::is_read_only_or_translocated(target) {
            return Err("当前应用位于只读卷或 App Translocation，无法原地更新。".into());
        }
        let parent = target.parent().ok_or("无法确认应用目录。")?;
        let probe = parent.join(format!(".r2wx-write-probe-{}", std::process::id()));
        std::fs::write(&probe, b"1").map_err(|e| format!("应用目录不可写：{e}"))?;
        let _ = std::fs::remove_file(&probe);
        Ok(())
    }

    fn is_backend_busy(&self) -> Result<bool, String> {
        self.shell.is_backend_busy_result()
    }

    fn shutdown_backend(&self) -> Result<(), String> {
        self.shell.shutdown_backend_idle_only()
    }

    fn release_single_instance(&self) {
        self.shell.release_single_instance();
    }

    fn stage_replacement(
        &self,
        artifact: &Path,
        target_parent: &Path,
        _asset: &PlatformAsset,
    ) -> Result<PathBuf, String> {
        match Platform::current() {
            Platform::Mac => updater::extract_macos_app_bundle(artifact, target_parent),
            Platform::Windows => {
                let staged = target_parent.join(format!(".r2wx-new-{}.exe", std::process::id()));
                std::fs::copy(artifact, &staged).map_err(|e| format!("复制新版 EXE 失败：{e}"))?;
                Ok(staged)
            }
            Platform::Other => Err("不支持的平台。".into()),
        }
    }

    fn launch_with_handoff(
        &self,
        target: &Path,
        ready_signal: &Path,
        old_path: &Path,
    ) -> Result<Box<dyn LaunchedProcess>, String> {
        let exec = launch_executable_for_target(target);
        let child = Command::new(exec)
            .arg("--update-handoff")
            .arg(ready_signal)
            .arg(old_path)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .map_err(|e| format!("启动新版本失败：{e}"))?;
        Ok(Box::new(ChildHandle(child)))
    }

    fn launch_rollback(&self, target: &Path) -> Result<(), String> {
        let exec = launch_executable_for_target(target);
        let mut child = Command::new(exec)
            .stdin(Stdio::null())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()
            .map_err(|e| format!("重启旧版本失败：{e}"))?;
        std::thread::sleep(Duration::from_millis(150));
        if let Ok(Some(status)) = child.try_wait() {
            if !status.success() {
                return Err(format!("旧版本重启后立即异常退出（退出码 {:?}）。", status.code()));
            }
        }
        self.rollback_launched.store(true, Ordering::SeqCst);
        Ok(())
    }
}

fn launch_executable_for_target(target: &Path) -> PathBuf {
    #[cfg(target_os = "macos")]
    {
        target.join("Contents").join("MacOS").join(identity::APP_PRODUCT_NAME)
    }
    #[cfg(not(target_os = "macos"))]
    {
        target.to_path_buf()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn capability_pattern_formats_port_80_and_ephemeral() {
        assert_eq!(kernel_capability_pattern(80), "http://127.0.0.1/*");
        assert_eq!(kernel_capability_pattern(18765), "http://127.0.0.1:18765/*");
    }
}
