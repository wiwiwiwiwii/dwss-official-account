//! Python 后端进程托管：`--shell-mode --ready-file <temp>` 启动、保持 stdin 管道打开、
//! 退出时先调用 `/api/shutdown` 等待 Word/PowerPoint 收尾再关闭 stdin 与 Job。

use std::{
    fs::{self, OpenOptions},
    io::{self, Write},
    path::{Path, PathBuf},
    process::{Child, ChildStdin, Command, Stdio},
    sync::atomic::{AtomicU64, Ordering},
    time::{Duration, Instant},
};

use serde::Deserialize;

use crate::{
    cli::{self, ShellOptions},
    http::{self, BackendEndpoint},
    logging,
};

#[cfg(unix)]
#[allow(dead_code)] // os::alive 位于本任务写范围外的 process_unix.rs，try_wait() == Ok(None) 已足够判断子进程存活
#[path = "process_unix.rs"]
mod os;
#[cfg(windows)]
#[allow(dead_code)] // os::alive 位于本任务写范围外的 process_windows.rs，try_wait() == Ok(None) 已足够判断子进程存活
#[path = "process_windows.rs"]
mod os;

#[cfg(windows)]
pub use os::port_listened;

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct RuntimePaths {
    pub python: PathBuf,
    pub gui_python: PathBuf,
    pub app_dir: PathBuf,
    pub resources_dir: Option<PathBuf>,
    pub bundled: bool,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ReadyInfo {
    pub url: String,
    pub port: u16,
    pub token: String,
    pub pid: Option<u32>,
    pub version: Option<String>,
}

impl ReadyInfo {
    pub fn endpoint(&self) -> BackendEndpoint {
        BackendEndpoint::from_ready(&self.url, self.port, self.token.clone())
    }
}

#[derive(Deserialize)]
struct ReadyJson {
    url: String,
    port: u16,
    token: String,
    pid: Option<u32>,
    version: Option<String>,
}

/// 解析 `--ready-file` 内容：优先 V4 JSON，兼容旧版纯 URL 文本。
pub fn parse_ready_content(raw: &str) -> Option<ReadyInfo> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    if trimmed.starts_with('{') {
        let parsed: ReadyJson = serde_json::from_str(trimmed).ok()?;
        return Some(ReadyInfo {
            url: parsed.url,
            port: parsed.port,
            token: parsed.token,
            pid: parsed.pid,
            version: parsed.version,
        });
    }
    let parsed_url = tauri::Url::parse(trimmed).ok()?;
    let port = parsed_url.port_or_known_default()?;
    let query_token = parsed_url
        .query_pairs()
        .find_map(|(k, v)| (k == "token").then(|| v.into_owned()));
    let path_token = parsed_url
        .path_segments()
        .and_then(|mut s| s.next().filter(|p| !p.is_empty()).map(String::from));
    let token = query_token.or(path_token).unwrap_or_default();
    Some(ReadyInfo {
        url: trimmed.to_string(),
        port,
        token,
        pid: None,
        version: None,
    })
}

pub fn build_python_command(runtime: &RuntimePaths, gui: bool, extra_args: &[String]) -> Command {
    let exe = if gui { &runtime.gui_python } else { &runtime.python };
    let mut cmd = Command::new(exe);
    cmd.args(["-B", "-E", "-s"]);
    if cfg!(windows) {
        cmd.args(["-X", "utf8"]);
    }
    if runtime.app_dir.join("report_to_wechat").join("app").join("cli.py").is_file() {
        cmd.args(["-m", "report_to_wechat.app.cli"]);
    } else {
        cmd.arg(runtime.app_dir.join("app.py"));
    }
    cmd.args(extra_args);
    cmd.current_dir(&runtime.app_dir);
    cmd.env("PYTHONDONTWRITEBYTECODE", "1");
    cmd.env("PYTHONUTF8", "1");
    if runtime.bundled {
        cmd.env("PYTHONNOUSERSITE", "1");
        cmd.env("R2WX_BUNDLED", "1");
        if let Some(resources_dir) = &runtime.resources_dir {
            cmd.env("R2WX_RESOURCES_DIR", resources_dir);
        }
    }
    #[cfg(target_os = "macos")]
    configure_mac_path(&mut cmd, exe);
    cmd
}

#[cfg(target_os = "macos")]
fn configure_mac_path(cmd: &mut Command, python_exe: &Path) {
    let mut parts: Vec<String> = Vec::new();
    if let Some(bin_dir) = python_exe.parent() {
        parts.push(bin_dir.to_string_lossy().into_owned());
    }
    parts.extend([
        "/opt/homebrew/bin".into(),
        "/usr/local/bin".into(),
        "/usr/bin".into(),
        "/bin".into(),
        "/usr/sbin".into(),
        "/sbin".into(),
    ]);
    cmd.env("PATH", parts.join(":"));
}

/// CLI 透传与浏览器回退：直接同步执行 Python 并返回退出码。
pub fn run_forwarded(runtime: &RuntimePaths, args: &[String], attach_console: bool) -> io::Result<i32> {
    if attach_console {
        #[cfg(windows)]
        crate::platform::attach_parent_console();
    }
    let mut cmd = build_python_command(runtime, false, args);
    cmd.stdin(Stdio::inherit()).stdout(Stdio::inherit()).stderr(Stdio::inherit());
    let status = cmd.status()?;
    Ok(status.code().unwrap_or(1))
}

pub struct BackendProcess {
    child: Child,
    stdin: Option<ChildStdin>,
    tree: os::Tree,
    ready_file: PathBuf,
    user_ready_file: Option<PathBuf>,
    pub ready: ReadyInfo,
}

impl BackendProcess {
    pub fn spawn_and_wait(
        runtime: &RuntimePaths,
        options: &ShellOptions,
        backend_log_path: &Path,
        timeout: Duration,
    ) -> Result<Self, String> {
        let ready_file = temp_ready_file();
        let args = cli::backend_args(options, &ready_file);
        let (stdout_file, _) = logging::open_backend_output_or_null(backend_log_path)
            .map_err(|e| format!("无法打开后端日志：{e}"))?;
        let stderr_file = stdout_file
            .try_clone()
            .map_err(|e| format!("无法复制后端日志句柄：{e}"))?;

        let mut cmd = build_python_command(runtime, true, &args);
        cmd.stdin(Stdio::piped())
            .stdout(Stdio::from(stdout_file))
            .stderr(Stdio::from(stderr_file));

        let (mut child, mut tree) = os::spawn(cmd).map_err(|e| format!("启动 Python 后端失败：{e}"))?;
        let stdin = child.stdin.take();
        let (ready, raw_ready) = match wait_ready(&mut child, &ready_file, timeout) {
            Ok(res) => res,
            Err(err) => {
                abort_spawned_child(stdin, &mut tree, &mut child, &ready_file);
                return Err(err);
            }
        };
        let owned_user_ready = match &options.ready_file {
            Some(user_ready) => {
                if let Err(err) = publish_ready_file(user_ready, raw_ready.as_bytes()) {
                    abort_spawned_child(stdin, &mut tree, &mut child, &ready_file);
                    return Err(format!("写入 --ready-file 失败：{err}"));
                }
                Some(user_ready.clone())
            }
            None => None,
        };
        Ok(Self {
            child,
            stdin,
            tree,
            ready_file,
            user_ready_file: owned_user_ready,
            ready,
        })
    }

    pub fn is_alive(&mut self) -> bool {
        matches!(self.child.try_wait(), Ok(None))
    }

    /// 更新专用原子空闲停机：调用 `POST /api/shutdown {"idle_only": true}`，
    /// 遇忙或状态未知时绝不调用 `/api/cancel` 或关闭 stdin，保证进行中的转换不受干扰。
    pub fn shutdown_idle_only(&mut self, wait_timeout: Duration) -> Result<(), String> {
        let endpoint = self.ready.endpoint();
        match http::request_idle_shutdown(&endpoint, Duration::from_secs(5)) {
            http::ShutdownOutcome::Accepted => {}
            http::ShutdownOutcome::Busy(msg) => {
                return Err(format!("当前有正在进行的转换任务，请完成后再更新：{msg}"));
            }
            http::ShutdownOutcome::Failed(msg) => {
                return Err(format!("无法确认本地后端空闲状态：{msg}"));
            }
        }
        drop(self.stdin.take());
        if self.wait_exit(wait_timeout) {
            self.cleanup_ready_files();
            return Ok(());
        }
        os::terminate(&mut self.tree, self.child.id(), false);
        if self.wait_exit(Duration::from_secs(2)) {
            self.cleanup_ready_files();
            return Ok(());
        }
        os::terminate(&mut self.tree, self.child.id(), true);
        let _ = self.child.wait();
        self.cleanup_ready_files();
        Ok(())
    }

    /// 按裁定顺序优雅退出：`/api/shutdown` → 等待后端完成 Word/PowerPoint 收尾 → 关 stdin → 关 Job/进程树。
    pub fn shutdown_gracefully(&mut self, wait_timeout: Duration) {
        let endpoint = self.ready.endpoint();
        if matches!(http::request_shutdown(&endpoint, Duration::from_secs(5)), http::ShutdownOutcome::Busy(_)) {
            let _ = http::request_cancel(&endpoint, Duration::from_secs(3));
            let _ = http::request_shutdown(&endpoint, Duration::from_secs(5));
        }
        // 关闭 stdin 触发后端 `--shell-mode` 的 EOF 兜底退出，同时保留 Job 对象直到后端完成 Office 收尾。
        drop(self.stdin.take());
        if self.wait_exit(wait_timeout) {
            self.cleanup_ready_files();
            return;
        }
        os::terminate(&mut self.tree, self.child.id(), false);
        if self.wait_exit(Duration::from_secs(2)) {
            self.cleanup_ready_files();
            return;
        }
        os::terminate(&mut self.tree, self.child.id(), true);
        let _ = self.child.wait();
        self.cleanup_ready_files();
    }

    fn wait_exit(&mut self, timeout: Duration) -> bool {
        let deadline = Instant::now() + timeout;
        while Instant::now() < deadline {
            if matches!(self.child.try_wait(), Ok(Some(_))) {
                return true;
            }
            std::thread::sleep(Duration::from_millis(60));
        }
        false
    }

    fn cleanup_ready_files(&self) {
        let _ = fs::remove_file(&self.ready_file);
        if let Some(user_ready) = &self.user_ready_file {
            let _ = fs::remove_file(user_ready);
        }
    }
}

impl Drop for BackendProcess {
    fn drop(&mut self) {
        drop(self.stdin.take());
        self.cleanup_ready_files();
    }
}

static READY_SEQ: AtomicU64 = AtomicU64::new(1);

fn abort_spawned_child(stdin: Option<ChildStdin>, tree: &mut os::Tree, child: &mut Child, ready_file: &Path) {
    drop(stdin);
    os::terminate(tree, child.id(), true);
    let _ = child.wait();
    let _ = fs::remove_file(ready_file);
}

pub fn publish_ready_file(path: &Path, data: &[u8]) -> io::Result<()> {
    let parent = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    fs::create_dir_all(parent)?;
    let (tmp_path, mut file) = create_unique_ready_temp(parent)?;
    let write_res = file.write_all(data).and_then(|()| file.sync_all());
    drop(file);
    if let Err(err) = write_res {
        let _ = fs::remove_file(&tmp_path);
        return Err(err);
    }
    if let Err(err) = fs::rename(&tmp_path, path) {
        let _ = fs::remove_file(&tmp_path);
        return Err(err);
    }
    Ok(())
}

fn create_unique_ready_temp(parent: &Path) -> io::Result<(PathBuf, fs::File)> {
    let pid = std::process::id();
    let nanos = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    for _ in 0..32 {
        let seq = READY_SEQ.fetch_add(1, Ordering::Relaxed);
        let candidate = parent.join(format!(".ready.{pid}.{nanos}.{seq}.tmp"));
        let mut opts = OpenOptions::new();
        opts.write(true).create_new(true);
        #[cfg(unix)]
        {
            use std::os::unix::fs::OpenOptionsExt;
            opts.mode(0o600);
        }
        match opts.open(&candidate) {
            Ok(file) => return Ok((candidate, file)),
            Err(err) if err.kind() == io::ErrorKind::AlreadyExists => continue,
            Err(err) => return Err(err),
        }
    }
    Err(io::Error::new(io::ErrorKind::AlreadyExists, "无法创建唯一就绪临时文件"))
}

fn temp_ready_file() -> PathBuf {
    let pid = std::process::id();
    let seq = READY_SEQ.fetch_add(1, Ordering::Relaxed);
    let nanos = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    std::env::temp_dir().join(format!("r2wx-ready-{pid}-{nanos}-{seq}.json"))
}

fn wait_ready(child: &mut Child, ready_file: &Path, timeout: Duration) -> Result<(ReadyInfo, String), String> {
    let deadline = Instant::now() + timeout;
    while Instant::now() < deadline {
        if let Ok(raw) = fs::read_to_string(ready_file) {
            if let Some(info) = parse_ready_content(&raw) {
                return Ok((info, raw));
            }
        }
        if let Ok(Some(status)) = child.try_wait() {
            return Err(format!("后端在就绪前退出（退出码 {:?}）。", status.code()));
        }
        std::thread::sleep(Duration::from_millis(50));
    }
    Err("等待本地后端就绪超时。".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn parses_v4_json_and_legacy_ready_file() {
        let v4 = r#"{"url":"http://127.0.0.1:54321/?token=tok99","port":54321,"token":"tok99","pid":888,"version":"v4.0.0 beta 1"}"#;
        let info = parse_ready_content(v4).unwrap();
        assert_eq!(info.port, 54321);
        assert_eq!(info.token, "tok99");
        assert_eq!(info.pid, Some(888));
        assert_eq!(info.endpoint().api_path("api/status"), "/api/status?token=tok99");

        let legacy = "http://127.0.0.1:54322/oldtok/\n";
        let info2 = parse_ready_content(legacy).unwrap();
        assert_eq!(info2.port, 54322);
        assert_eq!(info2.token, "oldtok");
        assert_eq!(info2.endpoint().api_path("api/shutdown"), "/oldtok/api/shutdown");
    }

    #[test]
    fn publish_ready_file_preserves_siblings_and_propagates_errors() {
        let dir = tempfile::tempdir().unwrap();
        let sibling = dir.path().join("run.ready.tmp");
        fs::write(&sibling, b"untouched").unwrap();
        let dest = dir.path().join("run.json");
        publish_ready_file(&dest, b"{\"port\":1}").unwrap();
        assert_eq!(fs::read(&dest).unwrap(), b"{\"port\":1}");
        assert_eq!(fs::read(&sibling).unwrap(), b"untouched");
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            assert_eq!(fs::metadata(&dest).unwrap().permissions().mode() & 0o777, 0o600);
        }

        let blocked = dir.path().join("not-a-dir");
        fs::write(&blocked, b"x").unwrap();
        assert!(publish_ready_file(&blocked.join("out.json"), b"{}").is_err());
    }

    #[test]
    fn build_python_command_sets_bundled_resources_env() {
        let rt = RuntimePaths {
            python: PathBuf::from("/app/python/bin/python3"),
            gui_python: PathBuf::from("/app/python/bin/python3"),
            app_dir: PathBuf::from("/app/resources/app"),
            resources_dir: Some(PathBuf::from("/app/resources")),
            bundled: true,
        };
        let cmd = build_python_command(&rt, true, &[]);
        let envs: std::collections::HashMap<_, _> = cmd
            .get_envs()
            .filter_map(|(k, v)| Some((k.to_string_lossy().into_owned(), v?.to_string_lossy().into_owned())))
            .collect();
        assert_eq!(envs.get("R2WX_BUNDLED").map(String::as_str), Some("1"));
        assert_eq!(envs.get("R2WX_RESOURCES_DIR").map(String::as_str), Some("/app/resources"));
    }
}
