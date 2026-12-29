//! macOS 运行时钩子回归测试：验证 `TaoAppDelegateParent::applicationShouldTerminate:` 与 `WKNavigationDelegate` 回调。

#[cfg(not(target_os = "macos"))]
fn main() {
    println!("mac_runtime_hooks: skipped (macOS only)");
}

#[cfg(target_os = "macos")]
fn main() {
    mac::run();
}

#[cfg(target_os = "macos")]
mod mac {
    use std::{
        ffi::c_void,
        sync::{
            atomic::{AtomicBool, AtomicUsize, Ordering},
            Arc, Mutex,
        },
        time::{Duration, Instant},
    };

    use objc2::{msg_send, runtime::AnyObject, sel, MainThreadMarker};
    use objc2_app_kit::NSApplication;
    use report_to_wechat_shell::platform;
    use tauri::{Manager, Url, WebviewUrl, WebviewWindowBuilder};

    static TERMINATE_CALLS: AtomicUsize = AtomicUsize::new(0);
    static FINISHED: AtomicBool = AtomicBool::new(false);

    type CFStringRef = *const c_void;

    #[link(name = "CoreFoundation", kind = "framework")]
    extern "C" {
        static kCFRunLoopDefaultMode: CFStringRef;
        fn CFRunLoopRunInMode(mode: CFStringRef, seconds: f64, return_after_source_handled: u8) -> i32;
    }

    extern "C" fn exit_guard() {
        if !FINISHED.load(Ordering::SeqCst) {
            eprintln!("FAILED: terminate: was not intercepted");
            unsafe { libc::_exit(1) };
        }
    }

    fn pump(seconds: f64) {
        unsafe {
            CFRunLoopRunInMode(kCFRunLoopDefaultMode, seconds, 0);
        }
    }

    fn check(cond: bool, msg: &str) {
        if cond {
            println!("ok: {msg}");
        } else {
            eprintln!("FAILED: {msg}");
            FINISHED.store(true, Ordering::SeqCst);
            std::process::exit(1);
        }
    }

    fn responds(obj: *mut AnyObject, selector: objc2::runtime::Sel) -> bool {
        if obj.is_null() {
            return false;
        }
        unsafe { msg_send![&*obj, respondsToSelector: selector] }
    }

    pub fn run() {
        unsafe { libc::atexit(exit_guard) };
        let mtm = MainThreadMarker::new().expect("harness = false runs on main thread");
        let failures: Arc<Mutex<Vec<String>>> = Arc::default();
        let recorded = failures.clone();
        let installed = Arc::new(AtomicBool::new(false));
        let installed_setup = installed.clone();

        #[allow(deprecated)]
        let mut app = tauri::Builder::default()
            .setup(move |app| {
                installed_setup.store(
                    platform::install_terminate_hook(|| {
                        TERMINATE_CALLS.fetch_add(1, Ordering::SeqCst);
                    }),
                    Ordering::SeqCst,
                );
                let win = WebviewWindowBuilder::new(app, "main", WebviewUrl::App("index.html".into())).build()?;
                platform::watch_navigation_failures(&win, move |d| recorded.lock().unwrap().push(d));
                Ok(())
            })
            .build(report_to_wechat_shell::lifecycle::context())
            .expect("build tauri app");
        #[allow(deprecated)]
        app.run_iteration(|_, _| {});
        check(installed.load(Ordering::SeqCst), "applicationShouldTerminate: installed");

        let ns_app = NSApplication::sharedApplication(mtm);
        let delegate: *mut AnyObject = unsafe { msg_send![&*ns_app, delegate] };
        check(responds(delegate, sel!(applicationShouldTerminate:)), "NSApp delegate responds");

        let win = app.get_webview_window("main").expect("main window");
        let nav_delegate = Arc::new(Mutex::new(0usize));
        let slot = nav_delegate.clone();
        win.with_webview(move |p| {
            let wv = p.inner() as *mut AnyObject;
            if !wv.is_null() {
                let d: *mut AnyObject = unsafe { msg_send![&*wv, navigationDelegate] };
                *slot.lock().unwrap() = d as usize;
            }
        })
        .unwrap();
        let deadline = Instant::now() + Duration::from_secs(5);
        while *nav_delegate.lock().unwrap() == 0 && Instant::now() < deadline {
            pump(0.05);
        }
        let nav_ptr = *nav_delegate.lock().unwrap() as *mut AnyObject;
        check(responds(nav_ptr, sel!(webView:didFailProvisionalNavigation:withError:)), "didFailProvisionalNavigation");
        check(responds(nav_ptr, sel!(webView:didFailNavigation:withError:)), "didFailNavigation");

        let port = (20_000u16..32_000)
            .find(|&p| std::net::TcpListener::bind(("127.0.0.1", p)).is_ok())
            .expect("available port");
        win.navigate(Url::parse(&format!("http://127.0.0.1:{port}/")).unwrap()).unwrap();
        let deadline = Instant::now() + Duration::from_secs(20);
        while failures.lock().unwrap().is_empty() && Instant::now() < deadline {
            pump(0.05);
        }
        check(!failures.lock().unwrap().is_empty(), "navigation failure callback fired");

        ns_app.terminate(None);
        pump(0.1);
        check(TERMINATE_CALLS.load(Ordering::SeqCst) == 1, "terminate: cancelled and routed");
        FINISHED.store(true, Ordering::SeqCst);
        std::process::exit(0);
    }
}
