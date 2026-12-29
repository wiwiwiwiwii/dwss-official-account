//! Windows 平台集成：单实例互斥量/激活事件、AUMID、父控制台附着、WebView2 检测、
//! MessageBoxW 确认框、跨 DPI 外框恢复与载荷解压宿主。

use std::{
    path::{Path, PathBuf},
    sync::Arc,
};

use webview2_com::{
    Microsoft::Web::WebView2::Win32::{
        GetAvailableCoreWebView2BrowserVersionString, ICoreWebView2Settings3, ICoreWebView2Settings6,
        COREWEBVIEW2_PROCESS_FAILED_KIND, COREWEBVIEW2_PROCESS_FAILED_KIND_BROWSER_PROCESS_EXITED,
        COREWEBVIEW2_PROCESS_FAILED_KIND_RENDER_PROCESS_EXITED, COREWEBVIEW2_WEB_ERROR_STATUS,
        COREWEBVIEW2_WEB_ERROR_STATUS_OPERATION_CANCELED,
    },
    NavigationCompletedEventHandler, ProcessFailedEventHandler,
};
use windows::{
    core::{Interface, HSTRING, PCWSTR, PWSTR},
    Win32::{
        Foundation::{CloseHandle, HWND},
        System::{
            Com::CoTaskMemFree,
            Console::{AttachConsole, GetStdHandle, ATTACH_PARENT_PROCESS, STD_OUTPUT_HANDLE},
            Diagnostics::ToolHelp::{
                CreateToolhelp32Snapshot, Process32FirstW, Process32NextW, PROCESSENTRY32W, TH32CS_SNAPPROCESS,
            },
            Threading::{
                CreateMutexW, OpenProcess, QueryFullProcessImageNameW, ReleaseMutex, WaitForSingleObject, INFINITE,
                PROCESS_NAME_WIN32, PROCESS_QUERY_LIMITED_INFORMATION,
            },
        },
        UI::{
            Shell::{SetCurrentProcessExplicitAppUserModelID, ShellExecuteW},
            WindowsAndMessaging::{
                MessageBoxW, SetWindowPos, IDYES, MB_DEFBUTTON2, MB_ICONERROR, MB_ICONWARNING, MB_OK, MB_YESNO,
                SWP_NOACTIVATE, SWP_NOSIZE, SWP_NOZORDER, SW_SHOWNORMAL,
            },
        },
    },
};

#[path = "windows_instance.rs"]
mod windows_instance;
pub use windows_instance::{
    acquire_instance, acquire_instance_with_retry, drain_pending_open_paths, listen_activation, Instance,
    InstanceAcquire,
};
use windows_instance::RawHandle;

use super::Reply;
use crate::identity;

pub fn before_launch() {
    // SAFETY: 设置任务栏分组 AUMID。
    unsafe {
        let _ = SetCurrentProcessExplicitAppUserModelID(&HSTRING::from(identity::WINDOWS_AUMID));
    }
}

pub fn attach_parent_console() {
    // SAFETY: GUI 子系统按需附着父进程控制台以输出 UTF-8 CLI 内容。
    unsafe {
        let usable = GetStdHandle(STD_OUTPUT_HANDLE).is_ok_and(|h| !h.is_invalid() && !h.0.is_null());
        if !usable {
            let _ = AttachConsole(ATTACH_PARENT_PROCESS);
        }
    }
}

pub fn usage_error(message: &str) {
    attach_parent_console();
    use std::io::Write;
    let mut err = std::io::stderr();
    if err.write_all(format!("{message}\n").as_bytes()).and_then(|_| err.flush()).is_err() {
        // SAFETY: 参数报错无父窗口。
        unsafe {
            MessageBoxW(
                None,
                &HSTRING::from(message),
                &HSTRING::from(identity::APP_DISPLAY_NAME),
                MB_OK | MB_ICONERROR,
            );
        }
    }
}

fn owner(window: Option<&tauri::WebviewWindow>) -> HWND {
    window.and_then(|w| w.hwnd().ok()).map(|h| HWND(h.0)).unwrap_or_default()
}

pub fn alert(window: &tauri::WebviewWindow, title: &str, message: &str, reply: Reply<()>) {
    // SAFETY: 模态提示框。
    unsafe {
        MessageBoxW(
            Some(owner(Some(window))),
            &HSTRING::from(message),
            &HSTRING::from(title),
            MB_OK | MB_ICONERROR,
        );
    }
    reply(());
}

pub fn confirm(
    window: &tauri::WebviewWindow,
    title: &str,
    message: &str,
    _confirm_label: &str,
    reply: Reply<bool>,
) {
    // SAFETY: 模态确认框，默认选中「否」。
    let yes = unsafe {
        MessageBoxW(
            Some(owner(Some(window))),
            &HSTRING::from(message),
            &HSTRING::from(title),
            MB_YESNO | MB_ICONWARNING | MB_DEFBUTTON2,
        ) == IDYES
    };
    reply(yes);
}

pub fn set_outer_bounds(window: &tauri::WebviewWindow, rect: crate::geometry::Rect) {
    let Ok(hwnd) = window.hwnd() else { return };
    let hwnd = HWND(hwnd.0);
    let (x, y, w, h) = (rect.x as i32, rect.y as i32, rect.width.max(1.0) as i32, rect.height.max(1.0) as i32);
    // SAFETY: 两步 SetWindowPos 处理跨 DPI 屏幕切换，避免外框漂移。
    unsafe {
        let _ = SetWindowPos(hwnd, None, x, y, 0, 0, SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOSIZE);
        let _ = SetWindowPos(hwnd, None, x, y, w, h, SWP_NOZORDER | SWP_NOACTIVATE);
    }
}

pub fn open_url(url: &str) -> bool {
    // SAFETY: 交给系统默认浏览器打开。
    let res = unsafe {
        ShellExecuteW(None, &HSTRING::from("open"), &HSTRING::from(url), None, None, SW_SHOWNORMAL)
    };
    res.0 as isize > 32
}

fn runtime_version(folder: Option<&Path>) -> Option<String> {
    let folder = folder.map(|f| HSTRING::from(f.as_os_str()));
    let mut version = PWSTR::null();
    // SAFETY: 输出指针由 CoTaskMemAlloc 分配，读取后释放。
    unsafe {
        let ptr = folder.as_ref().map(|f| PCWSTR(f.as_ptr())).unwrap_or(PCWSTR::null());
        GetAvailableCoreWebView2BrowserVersionString(ptr, &mut version).ok()?;
        if version.is_null() {
            return None;
        }
        let text = version.to_string().ok();
        CoTaskMemFree(Some(version.0 as *const _));
        text
    }
}

pub fn is_valid_webview2_folder(folder: &Path) -> bool {
    folder.join("msedgewebview2.exe").is_file()
}

pub fn discover_webview2(log: &dyn Fn(String)) -> bool {
    if let Some(env_dir) = std::env::var_os("WEBVIEW2_BROWSER_EXECUTABLE_FOLDER") {
        let folder = PathBuf::from(&env_dir);
        if is_valid_webview2_folder(&folder) {
            if let Some(version) = runtime_version(Some(&folder)) {
                log(format!("WebView2 env folder={} version={version}", folder.display()));
                return true;
            }
        }
        log(format!(
            "WEBVIEW2_BROWSER_EXECUTABLE_FOLDER 无效或缺少 msedgewebview2.exe，已忽略：{}",
            folder.display()
        ));
        std::env::remove_var("WEBVIEW2_BROWSER_EXECUTABLE_FOLDER");
    }
    if let Some(version) = runtime_version(None) {
        log(format!("WebView2 default discovery: {version}"));
        return true;
    }
    let mut candidates: Vec<(Vec<u64>, PathBuf)> = Vec::new();
    for base in ["ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA"]
        .iter()
        .filter_map(std::env::var_os)
    {
        for browser in ["EdgeWebView", "Edge"] {
            let root = Path::new(&base).join("Microsoft").join(browser).join("Application");
            let Ok(entries) = std::fs::read_dir(&root) else { continue };
            for entry in entries.flatten() {
                let name = entry.file_name().to_string_lossy().into_owned();
                let parts: Option<Vec<u64>> = name.split('.').map(|p| p.parse().ok()).collect();
                if let Some(parts) = parts {
                    if is_valid_webview2_folder(&entry.path()) {
                        candidates.push((parts, entry.path()));
                    }
                }
            }
        }
    }
    candidates.sort_by(|a, b| b.0.cmp(&a.0));
    for (_, folder) in candidates {
        if let Some(version) = runtime_version(Some(&folder)) {
            log(format!("WebView2 probe folder={} version={version}", folder.display()));
            std::env::set_var("WEBVIEW2_BROWSER_EXECUTABLE_FOLDER", &folder);
            return true;
        }
    }
    false
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ProcessFailure {
    Renderer,
    Browser,
}

pub fn configure_webview(
    window: &tauri::WebviewWindow,
    on_failure: Arc<dyn Fn(ProcessFailure) + Send + Sync>,
    on_navigation_failed: Arc<dyn Fn(String) + Send + Sync>,
) {
    let _ = window.with_webview(move |platform| {
        // SAFETY: 在 WebView2 UI 线程调用 COM 接口。
        unsafe {
            let Ok(core) = platform.controller().CoreWebView2() else { return };
            configure_webview_settings(&core);
            attach_webview_handlers(&core, on_failure, on_navigation_failed);
        }
    });
}

unsafe fn configure_webview_settings(core: &webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2) {
    let Ok(settings) = core.Settings() else { return };
    let _ = settings.SetAreDefaultContextMenusEnabled(false);
    let _ = settings.SetIsStatusBarEnabled(false);
    let _ = settings.SetAreDevToolsEnabled(cfg!(debug_assertions));
    if let Ok(s3) = settings.cast::<ICoreWebView2Settings3>() {
        let _ = s3.SetAreBrowserAcceleratorKeysEnabled(false);
    }
    if let Ok(s6) = settings.cast::<ICoreWebView2Settings6>() {
        let _ = s6.SetIsSwipeNavigationEnabled(false);
    }
}

unsafe fn attach_webview_handlers(
    core: &webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2,
    on_failure: Arc<dyn Fn(ProcessFailure) + Send + Sync>,
    on_navigation_failed: Arc<dyn Fn(String) + Send + Sync>,
) {
    let mut token = 0i64;
    let handler = ProcessFailedEventHandler::create(Box::new(move |_, args| {
        if let Some(args) = args {
            let mut kind = COREWEBVIEW2_PROCESS_FAILED_KIND::default();
            args.ProcessFailedKind(&mut kind)?;
            if kind == COREWEBVIEW2_PROCESS_FAILED_KIND_RENDER_PROCESS_EXITED {
                on_failure(ProcessFailure::Renderer);
            } else if kind == COREWEBVIEW2_PROCESS_FAILED_KIND_BROWSER_PROCESS_EXITED {
                on_failure(ProcessFailure::Browser);
            }
        }
        Ok(())
    }));
    let _ = core.add_ProcessFailed(&handler, &mut token);

    let completed = NavigationCompletedEventHandler::create(Box::new(move |_, args| {
        if let Some(args) = args {
            let mut success = windows::core::BOOL::default();
            args.IsSuccess(&mut success)?;
            if !success.as_bool() {
                let mut status = COREWEBVIEW2_WEB_ERROR_STATUS::default();
                args.WebErrorStatus(&mut status)?;
                if status != COREWEBVIEW2_WEB_ERROR_STATUS_OPERATION_CANCELED {
                    on_navigation_failed(format!("WebErrorStatus {}", status.0));
                }
            }
        }
        Ok(())
    }));
    let mut nav_token = 0i64;
    let _ = core.add_NavigationCompleted(&completed, &mut nav_token);
}

pub struct PayloadHost;

struct PreparationLock(RawHandle);
impl Drop for PreparationLock {
    fn drop(&mut self) {
        // SAFETY: 释放由本进程持有的命名互斥量。
        unsafe {
            let _ = ReleaseMutex(self.0.get());
            let _ = CloseHandle(self.0.get());
        }
    }
}

impl crate::payload::Host for PayloadHost {
    fn lock_preparation(&self) -> std::io::Result<Box<dyn std::any::Any>> {
        // SAFETY: 等待命名互斥量。
        unsafe {
            let mutex = CreateMutexW(None, false, &HSTRING::from(identity::WINDOWS_PREPARATION_MUTEX))
                .map_err(std::io::Error::other)?;
            let wait = WaitForSingleObject(mutex, INFINITE).0;
            if wait != 0 && wait != 0x80 {
                let _ = CloseHandle(mutex);
                return Err(std::io::Error::other("无法等待应用准备完成。"));
            }
            Ok(Box::new(PreparationLock(RawHandle(mutex.0 as isize))))
        }
    }

    fn idle(&self, directory: &Path) -> bool {
        python_running_under(directory).map(|running| !running).unwrap_or(false)
    }
}

fn python_running_under(directory: &Path) -> windows::core::Result<bool> {
    let prefix = format!("{}\\", directory.display().to_string().trim_end_matches('\\')).to_lowercase();
    // SAFETY: 只读进程快照与路径查询。
    unsafe {
        let snapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)?;
        let mut entry = PROCESSENTRY32W {
            dwSize: std::mem::size_of::<PROCESSENTRY32W>() as u32,
            ..Default::default()
        };
        let mut found = Process32FirstW(snapshot, &mut entry).is_ok();
        let mut running = false;
        while found && !running {
            let name = String::from_utf16_lossy(&entry.szExeFile).trim_end_matches('\0').to_lowercase();
            if name == "python.exe" || name == "pythonw.exe" {
                running = process_in_dir(entry.th32ProcessID, &prefix);
            }
            found = Process32NextW(snapshot, &mut entry).is_ok();
        }
        let _ = CloseHandle(snapshot);
        Ok(running)
    }
}

unsafe fn process_in_dir(pid: u32, prefix: &str) -> bool {
    let Ok(proc) = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) else {
        return true;
    };
    let mut buffer = vec![0u16; 32768];
    let mut size = buffer.len() as u32;
    let res = QueryFullProcessImageNameW(proc, PROCESS_NAME_WIN32, PWSTR(buffer.as_mut_ptr()), &mut size);
    let _ = CloseHandle(proc);
    match res {
        Ok(()) => String::from_utf16_lossy(&buffer[..size as usize]).to_lowercase().starts_with(prefix),
        Err(_) => true,
    }
}
