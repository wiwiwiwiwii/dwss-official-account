//! 外壳启动入口：CLI 分发、桌面窗口构建、WebView2 缺失浏览器回退与 Tauri 事件循环。

use std::{path::PathBuf, sync::Arc};

use tauri::{Manager, RunEvent, WindowEvent};

use crate::{
    cli::{self, CliAction, Platform, ShellOptions},
    commands,
    layout::{self, Layout},
    logging::ShellLog,
    platform, process, runtime, window,
};

pub use crate::shell_state::{Shell, Shown, UpdateGuard, MAIN_WINDOW, REBUILT_WINDOW};

pub fn context() -> tauri::Context<tauri::Wry> {
    tauri::generate_context!()
}

pub fn main() -> i32 {
    let platform = Platform::current();
    let args: Vec<String> = std::env::args().skip(1).collect();
    let cwd = std::env::current_dir().unwrap_or_else(|_| PathBuf::from("."));
    let action = match cli::parse(&args, &cwd) {
        Ok(action) => action,
        Err(err) => {
            #[cfg(windows)]
            platform::usage_error(&err.message);
            #[cfg(not(windows))]
            eprintln!("{}", err.message);
            return err.exit_code;
        }
    };
    let layout = layout::current_layout();
    match action {
        CliAction::ForwardCli(forward) => run_python_direct(&ShellOptions::default(), &layout, &forward, true),
        CliAction::RunBrowser(forward, opts) => run_python_direct(&opts, &layout, &forward, false),
        CliAction::RunShell(options) => run_desktop_shell(platform, options, layout),
    }
}

fn run_python_direct(options: &ShellOptions, layout: &Layout, args: &[String], attach_console: bool) -> i32 {
    match runtime::locate_runtime(options, layout, false, &|_, _| {}) {
        Ok(rt) => process::run_forwarded(&rt, args, attach_console).unwrap_or(1),
        Err(err) => {
            #[cfg(windows)]
            platform::usage_error(&err);
            #[cfg(not(windows))]
            eprintln!("{err}");
            1
        }
    }
}

#[cfg(windows)]
fn launch_browser_fallback(options: &ShellOptions, layout: &Layout, log: &ShellLog, reason: &str) -> i32 {
    log.log(reason);
    run_python_direct(options, layout, &cli::browser_fallback_args(options), false)
}

fn handle_app_build_error(err: tauri::Error, options: &ShellOptions, layout: &Layout, log: &ShellLog) -> i32 {
    log.log(format!("无法创建桌面窗口：{err}"));
    #[cfg(windows)]
    return launch_browser_fallback(options, layout, log, "WebView2 初始化失败，回退至系统默认浏览器");
    #[cfg(not(windows))]
    {
        let _ = (options, layout);
        1
    }
}

fn run_desktop_shell(platform: Platform, options: ShellOptions, layout: Layout) -> i32 {
    #[cfg(windows)]
    let initial_instance = if options.handoff.is_none() {
        match platform::acquire_instance(&layout.cache, &options.sources) {
            platform::InstanceAcquire::Primary(inst) => Some(inst),
            platform::InstanceAcquire::Activated { delivered } => return if delivered { 0 } else { 1 },
        }
    } else {
        None
    };
    platform::before_launch();
    let log = Arc::new(ShellLog::new(platform));
    log.set_directory(&layout.logs);
    log.log(format!("Shell started pid={}", std::process::id()));
    #[cfg(windows)]
    if !platform::discover_webview2(&|msg| log.log(msg)) {
        drop(initial_instance);
        return launch_browser_fallback(&options, &layout, &log, "WebView2 不可用，回退至系统默认浏览器");
    }
    let fallback_opts = options.clone();
    let fallback_layout = layout.clone();
    let app = match build_tauri_app(options, layout, log.clone()) {
        Ok(app) => app,
        Err(err) => {
            #[cfg(windows)]
            drop(initial_instance);
            return handle_app_build_error(err, &fallback_opts, &fallback_layout, &log);
        }
    };
    #[cfg(windows)]
    if let Some(inst) = initial_instance {
        if let Some(shell) = app.try_state::<Arc<Shell>>() {
            shell.inner().attach_instance(inst);
        }
    }
    run_event_loop(app);
    0
}

fn handle_window_event(win: &tauri::Window, event: &WindowEvent) {
    let Some(shell) = win.try_state::<Arc<Shell>>() else { return };
    match event {
        WindowEvent::CloseRequested { api, .. } => {
            if !shell.is_exiting() {
                api.prevent_close();
                shell.inner().request_quit();
            }
        }
        WindowEvent::DragDrop(drag) => window::handle_drag_drop(win, drag),
        WindowEvent::Moved(_) | WindowEvent::Resized(_) | WindowEvent::ScaleFactorChanged { .. } => {
            shell.track_bounds(win);
        }
        _ => {}
    }
}

fn setup_shell(app: &mut tauri::App, options: ShellOptions, layout: Layout, log: Arc<ShellLog>) -> tauri::Result<()> {
    let handle = app.handle().clone();
    let shell = Shell::new(handle.clone(), options, layout.clone(), log);
    app.manage(shell.clone());
    // 启动后端与 WebView 窗口初始化并行重叠，缩短冷启动等待；若建窗失败则中止提前启动的后端。
    shell.start_backend();
    let init_res: tauri::Result<()> = (|| {
        #[cfg(target_os = "macos")]
        handle.set_menu(window::build_mac_menu(&handle)?)?;
        let win = window::create_window(&handle, &shell, MAIN_WINDOW)?;
        window::restore_geometry(&win, &layout.window_state);
        win.show()?;
        let _ = win.set_focus();
        Ok(())
    })();
    if let Err(err) = init_res {
        shell.abort_startup();
        return Err(err);
    }
    shell.mark_window_ready();
    let _ = shell.navigate_to_backend_if_ready();
    #[cfg(target_os = "macos")]
    {
        let hook_shell = shell.clone();
        let _ = platform::install_terminate_hook(move || {
            let s = hook_shell.clone();
            let _ = s.app.clone().run_on_main_thread(move || s.request_quit());
        });
    }
    Ok(())
}

fn build_tauri_app(options: ShellOptions, layout: Layout, log: Arc<ShellLog>) -> tauri::Result<tauri::App> {
    let builder = tauri::Builder::default()
        .invoke_handler(tauri::generate_handler![
            commands::retry_connection,
            commands::copy_rich_html,
            commands::open_external,
            commands::apply_update,
        ])
        .on_window_event(handle_window_event)
        .on_menu_event(|app, event| {
            if let Some(shell) = app.try_state::<Arc<Shell>>() {
                if matches!(event.id().as_ref(), "quit" | "close") {
                    shell.inner().request_quit();
                }
            }
        });
    #[cfg(target_os = "macos")]
    let builder = builder.on_web_content_process_terminate(|webview| {
        if let Some(shell) = webview.try_state::<Arc<Shell>>() {
            shell.log.log("WKWebView content process terminated; reloading backend page");
            shell.reload_backend_page();
        }
    });
    builder.setup(move |app| setup_shell(app, options, layout, log).map_err(Into::into)).build(context())
}

fn run_event_loop(app: tauri::App) {
    app.run(|handle, event| match event {
        RunEvent::ExitRequested { api, .. } => {
            if let Some(shell) = handle.try_state::<Arc<Shell>>() {
                if !shell.is_exiting() {
                    api.prevent_exit();
                    shell.inner().request_quit();
                }
            }
        }
        #[cfg(target_os = "macos")]
        RunEvent::Reopen { .. } => {
            if let Some(win) = handle.try_state::<Arc<Shell>>().and_then(|s| s.window()) {
                let _ = win.show();
                let _ = win.unminimize();
                let _ = win.set_focus();
            }
        }
        _ => {}
    });
}
