//! 外壳运行时状态机：后端进程托管、独占更新守卫、1 秒监控暂停/恢复、忙态退出确认与 Windows 激活路径投递。

use std::{
    sync::{
        atomic::{AtomicBool, AtomicU16, Ordering},
        mpsc, Arc, Mutex,
    },
    time::Duration,
};

use serde_json::Value;
use tauri::{AppHandle, Manager, Url, WebviewWindow};

use crate::{
    cli::ShellOptions,
    commands,
    geometry::Rect,
    http, identity,
    layout::{self, Layout},
    logging::ShellLog,
    platform,
    process::BackendProcess,
    runtime, updater, window,
};

pub const MAIN_WINDOW: &str = "main";
pub const REBUILT_WINDOW: &str = "main-*";

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Shown {
    Status,
    Backend,
}

/// 独占更新守卫：更新进行期间挂起后台监控与并发退出请求，退出或回退时自动恢复。
pub struct UpdateGuard {
    shell: Arc<Shell>,
    keep_latched: bool,
}

impl UpdateGuard {
    pub fn commit_exit(&mut self) {
        self.keep_latched = true;
    }
}

impl Drop for UpdateGuard {
    fn drop(&mut self) {
        if !self.keep_latched {
            self.shell.updating.store(false, Ordering::SeqCst);
        }
    }
}

/// 耦合窗口就绪、后端就绪、页面导航与更新交接确认的状态门：
/// 仅当窗口已显示、后端已就绪且 `navigate` 真正成功返回 `Ok(())` 后，才触发一次更新交接确认。
#[derive(Default)]
struct StartupHandoffGate {
    window_ready: AtomicBool,
    backend_ready: AtomicBool,
    backend_navigated: AtomicBool,
    handoff_completed: AtomicBool,
}

impl StartupHandoffGate {
    fn mark_window_ready(&self) {
        self.window_ready.store(true, Ordering::SeqCst);
    }

    fn mark_backend_ready(&self) {
        self.backend_navigated.store(false, Ordering::SeqCst);
        self.backend_ready.store(true, Ordering::SeqCst);
    }

    fn try_navigate_and_handoff<Nav, Handoff>(
        &self,
        has_window: bool,
        navigate: Nav,
        complete_handoff: Handoff,
    ) -> Result<bool, String>
    where
        Nav: FnOnce() -> Result<(), String>,
        Handoff: FnOnce(),
    {
        if !has_window
            || !self.window_ready.load(Ordering::SeqCst)
            || !self.backend_ready.load(Ordering::SeqCst)
        {
            return Ok(false);
        }
        if self.backend_navigated.swap(true, Ordering::SeqCst) {
            return Ok(false);
        }
        if let Err(err) = navigate() {
            self.backend_navigated.store(false, Ordering::SeqCst);
            return Err(err);
        }
        if !self.handoff_completed.swap(true, Ordering::SeqCst) {
            complete_handoff();
        }
        Ok(true)
    }
}

pub struct Shell {
    pub app: AppHandle,
    pub log: Arc<ShellLog>,
    pub layout: Layout,
    options: ShellOptions,
    backend: Mutex<Option<BackendProcess>>,
    backend_port: AtomicU16,
    backend_url: Mutex<Option<Url>>,
    startup_gate: StartupHandoffGate,
    status_url: Mutex<Option<Url>>,
    shown: Mutex<Shown>,
    status_payload: Mutex<Value>,
    starting: AtomicBool,
    repair_next: AtomicBool,
    updating: AtomicBool,
    quitting: AtomicBool,
    exiting: AtomicBool,
    monitor_started: AtomicBool,
    capability_port: Mutex<Option<u16>>,
    window_label: Mutex<String>,
    normal_bounds: Mutex<Option<(Rect, f64)>>,
    #[cfg(windows)]
    instance: Mutex<Option<platform::Instance>>,
    #[cfg(windows)]
    pending_open_paths: Mutex<Vec<String>>,
}

impl Shell {
    pub fn new(app: AppHandle, options: ShellOptions, layout: Layout, log: Arc<ShellLog>) -> Arc<Self> {
        Arc::new(Self {
            app,
            log,
            layout,
            options,
            backend: Mutex::new(None),
            backend_port: AtomicU16::new(0),
            backend_url: Mutex::new(None),
            startup_gate: StartupHandoffGate::default(),
            status_url: Mutex::new(None),
            shown: Mutex::new(Shown::Status),
            status_payload: Mutex::new(serde_json::json!({ "text": "正在启动本地工作台…" })),
            starting: AtomicBool::new(false),
            repair_next: AtomicBool::new(false),
            updating: AtomicBool::new(false),
            quitting: AtomicBool::new(false),
            exiting: AtomicBool::new(false),
            monitor_started: AtomicBool::new(false),
            capability_port: Mutex::new(None),
            window_label: Mutex::new(MAIN_WINDOW.to_string()),
            normal_bounds: Mutex::new(None),
            #[cfg(windows)]
            instance: Mutex::new(None),
            #[cfg(windows)]
            pending_open_paths: Mutex::new(Vec::new()),
        })
    }

    pub fn is_exiting(&self) -> bool {
        self.exiting.load(Ordering::SeqCst)
    }

    pub fn window(&self) -> Option<WebviewWindow> {
        let label = self.current_window_label();
        self.app.get_webview_window(&label)
    }

    pub fn current_window_label(&self) -> String {
        self.window_label.lock().unwrap_or_else(|e| e.into_inner()).clone()
    }

    pub fn current_shown(&self) -> Shown {
        *self.shown.lock().unwrap_or_else(|e| e.into_inner())
    }

    pub fn is_backend_url(&self, url: &Url) -> bool {
        is_backend_origin(self.backend_port.load(Ordering::SeqCst), url)
    }

    pub fn is_allowed_navigation(&self, url: &Url) -> bool {
        let guard = self.status_url.lock().unwrap_or_else(|e| e.into_inner());
        is_allowed_navigation_url(self.backend_port.load(Ordering::SeqCst), guard.as_ref(), url)
    }

    pub fn on_page_started(&self, url: &Url) {
        self.update_shown(url);
    }

    pub fn on_page_finished(self: &Arc<Self>, url: &Url) {
        self.update_shown(url);
        if self.current_shown() == Shown::Status {
            if self.navigate_to_backend_if_ready().unwrap_or(false) {
                return;
            }
            let value = self.status_payload.lock().unwrap_or_else(|e| e.into_inner()).clone();
            self.push_status(&value);
        }
        #[cfg(windows)]
        if self.current_shown() == Shown::Backend {
            self.flush_pending_open_paths();
        }
    }

    pub fn mark_window_ready(&self) {
        self.startup_gate.mark_window_ready();
    }

    /// 后端就绪且主窗口已创建并显示时导航至工作台页面；仅在导航真正成功后才确认更新交接。
    pub fn navigate_to_backend_if_ready(self: &Arc<Self>) -> Result<bool, String> {
        let Some(target) = self.backend_url.lock().unwrap_or_else(|e| e.into_inner()).clone() else {
            return Ok(false);
        };
        let win = self.window();
        self.startup_gate.try_navigate_and_handoff(
            win.is_some(),
            || {
                let win = win.as_ref().ok_or_else(|| "主窗口不可用。".to_string())?;
                *self.shown.lock().unwrap_or_else(|e| e.into_inner()) = Shown::Backend;
                if let Err(err) = win.navigate(target) {
                    *self.shown.lock().unwrap_or_else(|e| e.into_inner()) = Shown::Status;
                    return Err(format!("打开工作台页面失败：{err}"));
                }
                Ok(())
            },
            || self.complete_handoff_if_needed(),
        )
    }

    fn update_shown(&self, url: &Url) {
        let mut status_guard = self.status_url.lock().unwrap_or_else(|e| e.into_inner());
        let shown = if self.is_backend_url(url) {
            Shown::Backend
        } else {
            if status_guard.is_none() && is_builtin_status_url(url) {
                *status_guard = Some(url.clone());
            }
            Shown::Status
        };
        *self.shown.lock().unwrap_or_else(|e| e.into_inner()) = shown;
    }

    pub fn set_status_text(&self, text: &str, retry: bool) {
        self.set_status_value(serde_json::json!({ "text": text, "retry": retry }));
    }

    #[cfg_attr(not(windows), allow(dead_code))]
    pub fn set_status_progress(&self, text: &str, fraction: Option<f64>) {
        self.set_status_value(serde_json::json!({
            "text": text,
            "progress": fraction,
            "sweep": fraction.is_none(),
        }));
    }

    fn set_status_value(&self, value: Value) {
        *self.status_payload.lock().unwrap_or_else(|e| e.into_inner()) = value.clone();
        self.push_status(&value);
    }

    fn push_status(&self, value: &Value) {
        if let Some(win) = self.window() {
            if self.current_shown() == Shown::Status {
                let _ = win.eval(format!("window.__shellStatus && window.__shellStatus({value})"));
            }
        }
    }

    pub fn track_bounds(&self, win: &tauri::Window) {
        if let Some(bounds) = window::capture_bounds(win) {
            *self.normal_bounds.lock().unwrap_or_else(|e| e.into_inner()) = Some(bounds);
        }
    }

    pub fn reload_backend_page(&self) {
        let url = self.backend_url.lock().unwrap_or_else(|e| e.into_inner()).clone();
        if let (Some(win), Some(target)) = (self.window(), url) {
            let _ = win.navigate(target);
        }
    }

    pub fn begin_update(self: &Arc<Self>) -> Result<UpdateGuard, String> {
        if self.exiting.load(Ordering::SeqCst) || self.quitting.load(Ordering::SeqCst) {
            return Err("应用正在退出，无法开始更新。".into());
        }
        if self
            .updating
            .compare_exchange(false, true, Ordering::SeqCst, Ordering::SeqCst)
            .is_err()
        {
            return Err("更新已在进行中，请勿重复点击。".into());
        }
        if self.exiting.load(Ordering::SeqCst) || self.quitting.load(Ordering::SeqCst) {
            self.updating.store(false, Ordering::SeqCst);
            return Err("应用正在退出，无法开始更新。".into());
        }
        Ok(UpdateGuard { shell: self.clone(), keep_latched: false })
    }

    pub fn is_backend_busy_result(&self) -> Result<bool, String> {
        let endpoint = {
            let guard = self.backend.lock().unwrap_or_else(|e| e.into_inner());
            guard.as_ref().map(|b| b.ready.endpoint())
        };
        let ep = endpoint.ok_or("本地后端尚未就绪。")?;
        check_busy_fast(&ep, Duration::from_secs(3)).map_err(|e| format!("无法查询后端状态：{e}"))
    }

    pub fn shutdown_backend_idle_only(&self) -> Result<(), String> {
        let mut backend = {
            let mut guard = self.backend.lock().unwrap_or_else(|e| e.into_inner());
            guard.take().ok_or("本地后端未运行。")?
        };
        if let Err(err) = backend.shutdown_idle_only(Duration::from_secs(15)) {
            *self.backend.lock().unwrap_or_else(|e| e.into_inner()) = Some(backend);
            return Err(err);
        }
        Ok(())
    }

    pub fn shutdown_backend_sync(&self) {
        let mut proc = self.backend.lock().unwrap_or_else(|e| e.into_inner()).take();
        if let Some(mut backend) = proc.take() {
            backend.shutdown_gracefully(Duration::from_secs(15));
        }
    }

    pub fn release_single_instance(&self) {
        #[cfg(windows)]
        {
            let _ = self.instance.lock().unwrap_or_else(|e| e.into_inner()).take();
        }
    }

    #[cfg(windows)]
    pub fn attach_instance(self: &Arc<Self>, inst: platform::Instance) {
        let shell = self.clone();
        platform::listen_activation(&inst, move || {
            let inner = shell.clone();
            let _ = shell.app.run_on_main_thread(move || inner.handle_windows_activation());
        });
        *self.instance.lock().unwrap_or_else(|e| e.into_inner()) = Some(inst);
    }

    #[cfg(windows)]
    fn handle_windows_activation(&self) {
        if let Some(win) = self.window() {
            let _ = win.unminimize();
            let _ = win.show();
            let _ = win.set_focus();
        }
        let paths = platform::drain_pending_open_paths(&self.layout.cache);
        if paths.is_empty() {
            return;
        }
        self.pending_open_paths.lock().unwrap_or_else(|e| e.into_inner()).extend(paths);
        if self.current_shown() == Shown::Backend {
            self.flush_pending_open_paths();
        }
    }

    #[cfg(windows)]
    fn flush_pending_open_paths(&self) {
        let paths = {
            let mut guard = self.pending_open_paths.lock().unwrap_or_else(|e| e.into_inner());
            std::mem::take(&mut *guard)
        };
        if !paths.is_empty() {
            if let Some(win) = self.window() {
                let _ = win.eval(crate::bridge::native_drop_script(&paths));
            }
        }
    }

    pub fn mark_repair_next(&self) {
        self.repair_next.store(true, Ordering::SeqCst);
    }

    /// 建窗或启动阶段失败时中止已提前启动或正在启动的后端，防止回退浏览器后残留孤立进程。
    pub fn abort_startup(&self) {
        self.exiting.store(true, Ordering::SeqCst);
        self.quitting.store(true, Ordering::SeqCst);
        self.shutdown_backend_sync();
    }

    pub fn start_backend(self: &Arc<Self>) {
        if self.exiting.load(Ordering::SeqCst) || self.starting.swap(true, Ordering::SeqCst) {
            return;
        }
        let shell = self.clone();
        std::thread::spawn(move || {
            if shell.exiting.load(Ordering::SeqCst) {
                shell.starting.store(false, Ordering::SeqCst);
                return;
            }
            shell.set_status_text("正在启动本地工作台…", false);
            let result = shell.boot_backend();
            shell.starting.store(false, Ordering::SeqCst);
            if let Err(err) = result {
                shell.repair_next.store(true, Ordering::SeqCst);
                if !shell.exiting.load(Ordering::SeqCst)
                    && !shell.quitting.load(Ordering::SeqCst)
                    && !shell.updating.load(Ordering::SeqCst)
                {
                    shell.log.log(format!("后端启动失败：{err}"));
                    shell.set_status_text(&format!("启动失败：{err}"), true);
                }
            }
        });
    }

    fn boot_backend(self: &Arc<Self>) -> Result<(), String> {
        if self.exiting.load(Ordering::SeqCst) {
            return Ok(());
        }
        let repair = self.repair_next.swap(false, Ordering::SeqCst);
        let runtime = runtime::locate_runtime(&self.options, &self.layout, repair, &|label, fraction| {
            self.set_status_progress(label, fraction);
        })?;
        if self.exiting.load(Ordering::SeqCst) {
            return Ok(());
        }
        self.set_status_text("正在连接本地服务…", false);
        let backend_log = self.layout.logs.join(layout::backend_log_name());
        let proc = BackendProcess::spawn_and_wait(&runtime, &self.options, &backend_log, Duration::from_secs(60))?;
        let port = proc.ready.port;
        let target = Url::parse(&proc.ready.url).map_err(|e| format!("后端地址无效：{e}"))?;
        if let Err(mut orphan) = commit_backend_unless_exiting(&self.exiting, &self.backend, proc) {
            self.log.log("启动已中止，关闭提前就绪的本地后端。");
            orphan.shutdown_gracefully(Duration::from_secs(15));
            return Ok(());
        }
        self.log.log(format!("本地后端已就绪 port={port}"));

        self.backend_port.store(port, Ordering::SeqCst);
        *self.backend_url.lock().unwrap_or_else(|e| e.into_inner()) = Some(target);
        if self.exiting.load(Ordering::SeqCst) {
            self.shutdown_backend_sync();
            return Ok(());
        }

        let mut cap_guard = self.capability_port.lock().unwrap_or_else(|e| e.into_inner());
        if *cap_guard != Some(port) {
            commands::grant_backend_capability(&self.app, port)?;
            *cap_guard = Some(port);
        }
        drop(cap_guard);
        if self.exiting.load(Ordering::SeqCst) {
            self.shutdown_backend_sync();
            return Ok(());
        }
        self.startup_gate.mark_backend_ready();
        self.navigate_to_backend_if_ready()?;
        self.spawn_backend_monitor();
        Ok(())
    }

    fn complete_handoff_if_needed(self: &Arc<Self>) {
        let Some(handoff) = &self.options.handoff else { return };
        let target = match commands::current_installation_target() {
            Ok(p) => p,
            Err(err) => {
                self.log.log(format!("跳过更新交接：{err}"));
                return;
            }
        };
        let shell_for_ack = self.clone();
        let on_ack = move || {
            #[cfg(windows)]
            if let Some(inst) = platform::acquire_instance_with_retry(Duration::from_secs(15)) {
                shell_for_ack.attach_instance(inst);
            } else {
                shell_for_ack.log.log("更新交接后未能接管 Windows 单实例锁。");
            }
            #[cfg(not(windows))]
            let _ = shell_for_ack;
        };
        if let Err(err) = updater::complete_handoff(handoff, &target, on_ack) {
            self.log.log(format!("更新交接失败（未删除旧版）：{err}"));
        }
    }

    fn spawn_backend_monitor(self: &Arc<Self>) {
        if self.monitor_started.swap(true, Ordering::SeqCst) {
            return;
        }
        let shell = self.clone();
        std::thread::spawn(move || loop {
            std::thread::sleep(Duration::from_secs(1));
            if shell.exiting.load(Ordering::SeqCst) {
                return;
            }
            if shell.quitting.load(Ordering::SeqCst) || shell.updating.load(Ordering::SeqCst) {
                continue;
            }
            let alive = {
                let mut guard = shell.backend.lock().unwrap_or_else(|e| e.into_inner());
                guard.as_mut().is_some_and(BackendProcess::is_alive)
            };
            if !alive {
                if shell.exiting.load(Ordering::SeqCst)
                    || shell.quitting.load(Ordering::SeqCst)
                    || shell.updating.load(Ordering::SeqCst)
                {
                    continue;
                }
                shell.log.log("本地后端已退出，关闭窗口。");
                shell.finish_exit_now();
                return;
            }
        });
    }

    pub fn request_quit(self: &Arc<Self>) {
        if self.updating.load(Ordering::SeqCst) {
            self.log.log("正在执行自动更新，忽略退出请求。");
            return;
        }
        if self.quitting.swap(true, Ordering::SeqCst) {
            return;
        }
        let shell = self.clone();
        std::thread::spawn(move || {
            if shell.is_backend_busy_result().unwrap_or(false) && !shell.confirm_busy_quit() {
                shell.quitting.store(false, Ordering::SeqCst);
                return;
            }
            if shell.updating.load(Ordering::SeqCst) {
                shell.quitting.store(false, Ordering::SeqCst);
                return;
            }
            shell.finish_exit_now();
        });
    }

    fn confirm_busy_quit(&self) -> bool {
        let Some(win) = self.window() else { return true };
        let (tx, rx) = mpsc::channel();
        let posted = self.app.run_on_main_thread(move || {
            platform::confirm(
                &win,
                identity::APP_DISPLAY_NAME,
                "当前有转换任务尚未完成，确定关闭并退出吗？",
                "退出",
                Box::new(move |ok| {
                    let _ = tx.send(ok);
                }),
            );
        });
        posted.is_ok() && rx.recv().unwrap_or(false)
    }

    pub fn finish_exit_now(&self) {
        if self.exiting.swap(true, Ordering::SeqCst) {
            return;
        }
        if let Some(win) = self.window() {
            let bounds = *self.normal_bounds.lock().unwrap_or_else(|e| e.into_inner());
            window::persist_geometry(&win, bounds, &self.layout.window_state);
        }
        self.shutdown_backend_sync();
        self.release_single_instance();
        #[cfg(target_os = "macos")]
        platform::permit_terminate();
        self.app.exit(0);
    }
}

fn is_backend_origin(backend_port: u16, url: &Url) -> bool {
    backend_port != 0
        && url.scheme() == "http"
        && url.host_str() == Some("127.0.0.1")
        && url.port_or_known_default() == Some(backend_port)
        && url.username().is_empty()
        && url.password().is_none()
}

fn is_builtin_status_url(url: &Url) -> bool {
    if !url.username().is_empty() || url.password().is_some() {
        return false;
    }
    match url.scheme() {
        "tauri" => url.host_str() == Some("localhost"),
        "http" | "https" => url.host_str() == Some("tauri.localhost") && url.port().is_none(),
        _ => false,
    }
}

fn is_allowed_navigation_url(backend_port: u16, status_url: Option<&Url>, url: &Url) -> bool {
    if is_backend_origin(backend_port, url) {
        return true;
    }
    match status_url {
        None => is_builtin_status_url(url),
        Some(status) => {
            url.username().is_empty()
                && url.password().is_none()
                && status.scheme() == url.scheme()
                && status.host_str() == url.host_str()
                && status.port_or_known_default() == url.port_or_known_default()
        }
    }
}

fn commit_backend_unless_exiting<T>(exiting: &AtomicBool, slot: &Mutex<Option<T>>, proc: T) -> Result<(), T> {
    let mut guard = slot.lock().unwrap_or_else(|e| e.into_inner());
    if exiting.load(Ordering::SeqCst) {
        return Err(proc);
    }
    *guard = Some(proc);
    Ok(())
}

fn busy_only_status_path(endpoint: &http::BackendEndpoint) -> String {
    let base = endpoint.api_path("api/status");
    let sep = if base.contains('?') { '&' } else { '?' };
    format!("{base}{sep}busy_only=1")
}

/// 走 `/api/status?busy_only=1` 无锁快路径，避免退出/更新检查被依赖探测 `_dep_lock` 阻塞。
fn check_busy_fast(endpoint: &http::BackendEndpoint, timeout: Duration) -> std::io::Result<bool> {
    let path = busy_only_status_path(endpoint);
    let headers: Vec<(&str, &str)> = if endpoint.token.is_empty() {
        Vec::new()
    } else {
        vec![("X-Auth-Token", endpoint.token.as_str())]
    };
    let resp = http::get(endpoint.port, &path, &headers, timeout)?;
    if resp.status != 200 {
        return Err(std::io::Error::other(format!("status returned HTTP {}", resp.status)));
    }
    let json = resp
        .json()
        .ok_or_else(|| std::io::Error::new(std::io::ErrorKind::InvalidData, "bad status json"))?;
    Ok(json.get("busy").and_then(serde_json::Value::as_bool).unwrap_or(false))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::{
        io::{Read, Write},
        net::TcpListener,
    };

    #[test]
    fn busy_only_status_path_appends_query_param_cleanly() {
        let query_ep = http::BackendEndpoint::from_ready("http://127.0.0.1:9000/?token=abc", 9000, "abc".into());
        assert_eq!(busy_only_status_path(&query_ep), "/api/status?token=abc&busy_only=1");

        let prefixed_ep = http::BackendEndpoint::from_ready("http://127.0.0.1:9000/abc/", 9000, "abc".into());
        assert_eq!(busy_only_status_path(&prefixed_ep), "/abc/api/status?busy_only=1");

        let bare_ep = http::BackendEndpoint::from_ready("http://127.0.0.1:9000/", 9000, String::new());
        assert_eq!(busy_only_status_path(&bare_ep), "/api/status?busy_only=1");
    }

    #[test]
    fn check_busy_fast_queries_busy_only_endpoint() {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let port = listener.local_addr().unwrap().port();
        let server = std::thread::spawn(move || {
            let (mut sock, _) = listener.accept().unwrap();
            let mut buf = [0u8; 1024];
            let n = sock.read(&mut buf).unwrap();
            let req = String::from_utf8_lossy(&buf[..n]);
            assert!(
                req.starts_with("GET /api/status?token=t1&busy_only=1 HTTP/1.1"),
                "unexpected request line: {req}"
            );
            sock.write_all(b"HTTP/1.1 200 OK\r\nContent-Length: 13\r\n\r\n{\"busy\":true}")
                .unwrap();
        });
        let ep = http::BackendEndpoint::from_ready(&format!("http://127.0.0.1:{port}/?token=t1"), port, "t1".into());
        assert!(check_busy_fast(&ep, Duration::from_secs(3)).unwrap());
        server.join().unwrap();
    }

    #[test]
    fn startup_handoff_gate_defers_until_window_and_navigation_succeed() {
        let gate = StartupHandoffGate::default();
        let mut nav_count = 0;
        let mut handoff_count = 0;

        // Backend finishes before window is created/shown -> Ok(false), must NOT confirm handoff.
        gate.mark_backend_ready();
        let res = gate.try_navigate_and_handoff(
            false,
            || {
                nav_count += 1;
                Ok(())
            },
            || handoff_count += 1,
        );
        assert!(!res.unwrap());
        assert_eq!(nav_count, 0);
        assert_eq!(handoff_count, 0);

        // Even if window handle exists before show() finishes, window_ready=false still returns Ok(false).
        let res = gate.try_navigate_and_handoff(
            true,
            || {
                nav_count += 1;
                Ok(())
            },
            || handoff_count += 1,
        );
        assert!(!res.unwrap());
        assert_eq!(nav_count, 0);
        assert_eq!(handoff_count, 0);

        // Navigation error must NOT confirm handoff and must allow retry.
        gate.mark_window_ready();
        let err = gate.try_navigate_and_handoff(
            true,
            || {
                nav_count += 1;
                Err("nav failed".into())
            },
            || handoff_count += 1,
        );
        assert!(err.is_err());
        assert_eq!(nav_count, 1);
        assert_eq!(handoff_count, 0);

        // Once navigation succeeds, Ok(true) is returned and handoff is confirmed once.
        let ok = gate.try_navigate_and_handoff(
            true,
            || {
                nav_count += 1;
                Ok(())
            },
            || handoff_count += 1,
        );
        assert!(ok.unwrap());
        assert_eq!(nav_count, 2);
        assert_eq!(handoff_count, 1);

        // Redundant call after navigation is a no-op.
        let dup = gate.try_navigate_and_handoff(
            true,
            || {
                nav_count += 1;
                Ok(())
            },
            || handoff_count += 1,
        );
        assert!(!dup.unwrap());
        assert_eq!(nav_count, 2);
        assert_eq!(handoff_count, 1);

        // Backend restart re-navigates without duplicating handoff confirmation.
        gate.mark_backend_ready();
        let restart = gate.try_navigate_and_handoff(
            true,
            || {
                nav_count += 1;
                Ok(())
            },
            || handoff_count += 1,
        );
        assert!(restart.unwrap());
        assert_eq!(nav_count, 3);
        assert_eq!(handoff_count, 1);
    }

    #[test]
    fn startup_handoff_gate_defers_when_window_ready_before_backend() {
        let gate = StartupHandoffGate::default();
        let mut handoff_count = 0;

        gate.mark_window_ready();
        let res = gate.try_navigate_and_handoff(true, || Ok(()), || handoff_count += 1);
        assert!(!res.unwrap());
        assert_eq!(handoff_count, 0);

        gate.mark_backend_ready();
        let res = gate.try_navigate_and_handoff(true, || Ok(()), || handoff_count += 1);
        assert!(res.unwrap());
        assert_eq!(handoff_count, 1);
    }

    #[test]
    fn allowed_navigation_restricts_unknown_status_url_to_builtin_tauri_origins() {
        let port = 54321;
        // status_url is None (e.g. backend became ready before status page finished loading)
        for allowed in [
            "tauri://localhost/index.html",
            "http://tauri.localhost/index.html",
            "https://tauri.localhost/index.html",
            "http://127.0.0.1:54321/?token=abc",
            "http://127.0.0.1:54321/job/1",
        ] {
            let url = Url::parse(allowed).unwrap();
            assert!(
                is_allowed_navigation_url(port, None, &url),
                "expected allowed when status_url is None: {allowed}"
            );
        }

        for denied in [
            "https://example.com/",
            "http://example.com/",
            "http://127.0.0.1:54322/",
            "http://tauri.localhost:8080/index.html",
            "https://tauri.localhost:8443/index.html",
            "tauri://evil.example/index.html",
            "http://user@tauri.localhost/index.html",
            "file:///etc/passwd",
            "javascript:alert(1)",
        ] {
            let url = Url::parse(denied).unwrap();
            assert!(
                !is_allowed_navigation_url(port, None, &url),
                "expected denied when status_url is None: {denied}"
            );
        }

        // status_url is recorded -> matches same scheme, host, and port without credentials
        let recorded = Url::parse("tauri://localhost/index.html").unwrap();
        assert!(is_allowed_navigation_url(
            port,
            Some(&recorded),
            &Url::parse("tauri://localhost/other.html").unwrap()
        ));
        assert!(!is_allowed_navigation_url(
            port,
            Some(&recorded),
            &Url::parse("https://example.com/").unwrap()
        ));
        assert!(!is_allowed_navigation_url(
            port,
            Some(&recorded),
            &Url::parse("tauri://user@localhost/index.html").unwrap()
        ));
    }

    #[test]
    fn commit_backend_unless_exiting_rejects_after_abort() {
        let exiting = AtomicBool::new(false);
        let slot: Mutex<Option<&str>> = Mutex::new(None);
        assert_eq!(commit_backend_unless_exiting(&exiting, &slot, "proc-1"), Ok(()));
        assert_eq!(*slot.lock().unwrap(), Some("proc-1"));

        exiting.store(true, Ordering::SeqCst);
        let slot2: Mutex<Option<&str>> = Mutex::new(None);
        assert_eq!(
            commit_backend_unless_exiting(&exiting, &slot2, "proc-2"),
            Err("proc-2")
        );
        assert_eq!(*slot2.lock().unwrap(), None);
    }
}
