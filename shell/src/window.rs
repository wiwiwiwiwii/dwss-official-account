//! 窗口构建、原生拖放事件转发、macOS 菜单栏与几何位置持久化。

use std::{
    path::Path,
    sync::{
        atomic::{AtomicBool, Ordering},
        Arc,
    },
};

use tauri::{
    webview::{NewWindowResponse, PageLoadEvent},
    AppHandle, DragDropEvent, Manager, PhysicalPosition, WebviewUrl, WebviewWindow, WebviewWindowBuilder,
};
#[cfg(target_os = "macos")]
use tauri::{
    menu::{AboutMetadata, Menu, MenuItem, PredefinedMenuItem, Submenu, WINDOW_SUBMENU_ID},
    LogicalPosition, LogicalSize,
};

use crate::{
    bridge,
    geometry::{self, Rect},
    identity,
    lifecycle::Shell,
    platform,
};
#[cfg(windows)]
use crate::geometry::Screen;

/// 构建桌面主窗口：开启 `incognito(true)`、保留 Tauri 原生拖放拦截以获取真实本地路径。
pub fn create_window(app: &AppHandle, shell: &Arc<Shell>, label: &str) -> tauri::Result<WebviewWindow> {
    let nav_shell = shell.clone();
    let new_win_shell = shell.clone();
    let load_shell = shell.clone();

    let builder = WebviewWindowBuilder::new(app, label, WebviewUrl::App("index.html".into()))
        .title(identity::APP_DISPLAY_NAME)
        .inner_size(geometry::DEFAULT_WIDTH, geometry::DEFAULT_HEIGHT)
        .min_inner_size(geometry::MIN_CONTENT_WIDTH, geometry::MIN_CONTENT_HEIGHT)
        .visible(false)
        .center()
        .incognito(true)
        .initialization_script(bridge::init_script())
        .on_navigation(move |url| {
            if nav_shell.is_allowed_navigation(url) {
                return true;
            }
            platform::open_external(url.as_str());
            false
        })
        .on_new_window(move |url, _features| {
            if new_win_shell.is_backend_url(&url) {
                if let Some(win) = new_win_shell.window() {
                    let _ = win.navigate(url);
                }
            } else {
                platform::open_external(url.as_str());
            }
            NewWindowResponse::Deny
        })
        .on_download(|_, _| false)
        .on_page_load(move |_, payload| match payload.event() {
            PageLoadEvent::Started => load_shell.on_page_started(payload.url()),
            PageLoadEvent::Finished => load_shell.on_page_finished(payload.url()),
        });

    #[cfg(windows)]
    let builder = builder
        .zoom_hotkeys_enabled(true)
        .data_directory(shell.layout.cache.join(identity::WEBVIEW2_DATA_SUBDIR))
        .additional_browser_args(
            "--disable-features=ElasticOverscroll,msWebOOUI,msPdfOOUI,msSmartScreenProtection \
             --disable-background-networking",
        );

    let window = builder.build()?;
    attach_platform_webview_hooks(&window, shell);
    Ok(window)
}

fn attach_platform_webview_hooks(window: &WebviewWindow, shell: &Arc<Shell>) {
    #[cfg(target_os = "macos")]
    {
        let log = shell.log.clone();
        platform::watch_navigation_failures(window, move |detail| {
            log.log(format!("WKWebView navigation failed: {detail}"));
        });
    }
    #[cfg(windows)]
    {
        let fail_shell = shell.clone();
        let nav_log = shell.log.clone();
        platform::configure_webview(
            window,
            Arc::new(move |kind| {
                fail_shell.log.log(format!("WebView2 process failure: {kind:?}"));
                fail_shell.reload_backend_page();
            }),
            Arc::new(move |detail| {
                nav_log.log(format!("WebView2 navigation failed: {detail}"));
            }),
        );
    }
    #[cfg(not(any(target_os = "macos", windows)))]
    {
        let _ = (window, shell);
    }
}

static DRAG_ACTIVE: AtomicBool = AtomicBool::new(false);

pub fn handle_drag_drop(window: &tauri::Window, event: &DragDropEvent) {
    let Some(webview) = window.app_handle().get_webview_window(window.label()) else {
        return;
    };
    match event {
        DragDropEvent::Enter { .. } => {
            DRAG_ACTIVE.store(true, Ordering::Relaxed);
            let _ = webview.eval(bridge::native_drag_state_script(true));
        }
        DragDropEvent::Over { .. } => {
            // 拖放悬停以 60-120 Hz 触发，状态未变时跳过重复 eval。
            if !DRAG_ACTIVE.swap(true, Ordering::Relaxed) {
                let _ = webview.eval(bridge::native_drag_state_script(true));
            }
        }
        DragDropEvent::Leave => {
            DRAG_ACTIVE.store(false, Ordering::Relaxed);
            let _ = webview.eval(bridge::native_drag_state_script(false));
        }
        DragDropEvent::Drop { paths, .. } => {
            DRAG_ACTIVE.store(false, Ordering::Relaxed);
            let _ = webview.eval(bridge::native_drag_state_script(false));
            let strings: Vec<String> = paths.iter().map(|p| p.to_string_lossy().into_owned()).collect();
            let _ = webview.eval(bridge::native_drop_script(&strings));
        }
        _ => {}
    }
}

#[cfg(target_os = "macos")]
pub fn build_mac_menu(app: &AppHandle) -> tauri::Result<Menu<tauri::Wry>> {
    let name = identity::APP_DISPLAY_NAME;
    let about = AboutMetadata {
        name: Some(name.into()),
        version: Some(identity::VERSION_DISPLAY.into()),
        ..Default::default()
    };
    let app_menu = Submenu::with_items(
        app,
        name,
        true,
        &[
            &PredefinedMenuItem::about(app, Some(&format!("关于{name}")), Some(about))?,
            &PredefinedMenuItem::separator(app)?,
            &PredefinedMenuItem::hide(app, Some(&format!("隐藏{name}")))?,
            &PredefinedMenuItem::hide_others(app, Some("隐藏其他"))?,
            &PredefinedMenuItem::show_all(app, Some("全部显示"))?,
            &PredefinedMenuItem::separator(app)?,
            &MenuItem::with_id(app, "quit", format!("退出{name}"), true, Some("CmdOrCtrl+Q"))?,
        ],
    )?;
    let edit_menu = Submenu::with_items(
        app,
        "编辑",
        true,
        &[
            &PredefinedMenuItem::undo(app, Some("撤销"))?,
            &PredefinedMenuItem::redo(app, Some("重做"))?,
            &PredefinedMenuItem::separator(app)?,
            &PredefinedMenuItem::cut(app, Some("剪切"))?,
            &PredefinedMenuItem::copy(app, Some("复制"))?,
            &PredefinedMenuItem::paste(app, Some("粘贴"))?,
            &PredefinedMenuItem::select_all(app, Some("全选"))?,
        ],
    )?;
    let window_menu = Submenu::with_id_and_items(
        app,
        WINDOW_SUBMENU_ID,
        "窗口",
        true,
        &[
            &PredefinedMenuItem::minimize(app, Some("最小化"))?,
            &MenuItem::with_id(app, "close", "关闭", true, Some("CmdOrCtrl+W"))?,
        ],
    )?;
    Menu::with_items(app, &[&app_menu, &edit_menu, &window_menu])
}

pub fn restore_geometry(window: &WebviewWindow, state_path: &Path) {
    let Some(saved) = geometry::read_state(state_path) else {
        return;
    };
    let Ok(monitors) = window.available_monitors() else {
        return;
    };
    if monitors.is_empty() {
        return;
    }
    #[cfg(target_os = "macos")]
    restore_mac_geometry(window, &saved, &monitors);
    #[cfg(windows)]
    restore_windows_geometry(window, &saved, &monitors);
    #[cfg(not(any(target_os = "macos", windows)))]
    let _ = (saved, monitors);
}

#[cfg(target_os = "macos")]
fn restore_mac_geometry(window: &WebviewWindow, saved: &serde_json::Value, monitors: &[tauri::Monitor]) {
    let primary_height = monitors[0].size().height as f64 / monitors[0].scale_factor();
    let visible: Vec<Rect> = monitors
        .iter()
        .map(|m| {
            let s = m.scale_factor();
            let wa = m.work_area();
            Rect::new(
                wa.position.x as f64 / s,
                wa.position.y as f64 / s,
                wa.size.width as f64 / s,
                wa.size.height as f64 / s,
            )
        })
        .collect();
    if let Some(rect) = geometry::mac_restore(saved, &visible, primary_height) {
        let _ = window.set_position(LogicalPosition::new(rect.x, rect.y));
        let h = (rect.height - geometry::MAC_TITLE_BAR).max(geometry::MIN_CONTENT_HEIGHT);
        let _ = window.set_size(LogicalSize::new(rect.width, h));
    }
}

#[cfg(windows)]
fn restore_windows_geometry(window: &WebviewWindow, saved: &serde_json::Value, monitors: &[tauri::Monitor]) {
    let screens: Vec<Screen> = monitors
        .iter()
        .map(|m| {
            let wa = m.work_area();
            Screen {
                work_area: Rect::new(
                    wa.position.x as f64,
                    wa.position.y as f64,
                    wa.size.width as f64,
                    wa.size.height as f64,
                ),
                scale: m.scale_factor(),
            }
        })
        .collect();
    let rect = geometry::windows_restore(saved, &screens, 0);
    platform::set_outer_bounds(window, rect);
}

pub fn capture_bounds(window: &tauri::Window) -> Option<(Rect, f64)> {
    if window.is_minimized().unwrap_or(false) || window.is_maximized().unwrap_or(false) {
        return None;
    }
    let scale = window.scale_factor().ok()?;
    let pos: PhysicalPosition<i32> = window.outer_position().ok()?;
    let size = window.outer_size().ok()?;
    Some((
        Rect::new(pos.x as f64, pos.y as f64, size.width as f64, size.height as f64),
        scale,
    ))
}

pub fn persist_geometry(window: &WebviewWindow, bounds: Option<(Rect, f64)>, state_path: &Path) {
    let Some((rect, scale)) = bounds else {
        return;
    };
    #[cfg(target_os = "macos")]
    {
        let primary_height = window
            .primary_monitor()
            .ok()
            .flatten()
            .map(|m| m.size().height as f64 / m.scale_factor())
            .unwrap_or(900.0);
        let logical = Rect::new(rect.x / scale, rect.y / scale, rect.width / scale, rect.height / scale);
        let _ = geometry::write_state(state_path, &geometry::mac_save(logical, primary_height));
    }
    #[cfg(windows)]
    {
        let _ = window;
        let _ = geometry::write_state(state_path, &geometry::windows_save(rect, scale));
    }
    #[cfg(not(any(target_os = "macos", windows)))]
    {
        let _ = (window, rect, scale, state_path);
    }
}
