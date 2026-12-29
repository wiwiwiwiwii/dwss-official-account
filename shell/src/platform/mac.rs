//! macOS 平台集成：`TaoAppDelegateParent::applicationShouldTerminate:` 与 `WKNavigationDelegate` 运行时钩子、
//! `NSAlert` 窗口 sheet、只读/App Translocation 检测与外链打开。

use std::{
    cell::Cell,
    path::{Path, PathBuf},
    process::{Command, Stdio},
    sync::{
        atomic::{AtomicBool, Ordering},
        OnceLock,
    },
};

use block2::RcBlock;
use objc2::{
    ffi, msg_send,
    rc::Retained,
    runtime::{AnyClass, AnyObject, Imp, Sel},
    sel, MainThreadMarker,
};
use objc2_app_kit::{NSAlert, NSApplication, NSButtonCell, NSWindow};
use objc2_foundation::{NSBundle, NSNumber, NSString, NSUserDefaults};

use super::Reply;

pub fn before_launch() {
    let defaults = NSUserDefaults::standardUserDefaults();
    defaults.setBool_forKey(true, &NSString::from_str("ApplePersistenceIgnoreState"));
}

pub fn info_string(key: &str) -> Option<String> {
    let value = NSBundle::mainBundle().objectForInfoDictionaryKey(&NSString::from_str(key))?;
    value.downcast::<NSString>().ok().map(|text| text.to_string())
}

pub fn info_bool(key: &str) -> bool {
    NSBundle::mainBundle()
        .objectForInfoDictionaryKey(&NSString::from_str(key))
        .and_then(|value| value.downcast::<NSNumber>().ok())
        .is_some_and(|number| number.boolValue())
}

pub fn bundle_root() -> Option<PathBuf> {
    let exe = std::env::current_exe().ok()?;
    let macos = exe.parent()?;
    let contents = macos.parent()?;
    (macos.file_name()? == "MacOS" && contents.file_name()? == "Contents")
        .then(|| contents.parent().map(Path::to_path_buf))?
}

static PERMIT_TERMINATE: AtomicBool = AtomicBool::new(false);
static TERMINATE_HOOK: OnceLock<Box<dyn Fn() + Send + Sync>> = OnceLock::new();

const NS_TERMINATE_CANCEL: usize = 0;
const NS_TERMINATE_NOW: usize = 1;

extern "C-unwind" fn should_terminate(_this: *mut AnyObject, _cmd: Sel, _sender: *mut AnyObject) -> usize {
    if PERMIT_TERMINATE.load(Ordering::SeqCst) {
        return NS_TERMINATE_NOW;
    }
    if let Some(hook) = TERMINATE_HOOK.get() {
        hook();
    }
    NS_TERMINATE_CANCEL
}

pub fn install_terminate_hook(hook: impl Fn() + Send + Sync + 'static) -> bool {
    let _ = TERMINATE_HOOK.set(Box::new(hook));
    let Some(class) = AnyClass::get(c"TaoAppDelegateParent") else {
        return false;
    };
    // SAFETY: 签名 `NSApplicationTerminateReply (id self, SEL _cmd, NSApplication *sender)`，编码 Q@:@。
    unsafe {
        let imp: Imp = std::mem::transmute::<
            extern "C-unwind" fn(*mut AnyObject, Sel, *mut AnyObject) -> usize,
            Imp,
        >(should_terminate);
        ffi::class_addMethod(
            class as *const AnyClass as *mut AnyClass,
            sel!(applicationShouldTerminate:),
            imp,
            c"Q@:@".as_ptr(),
        )
        .as_bool()
    }
}

pub fn permit_terminate() {
    PERMIT_TERMINATE.store(true, Ordering::SeqCst);
}

static NAVIGATION_FAILED: OnceLock<Box<dyn Fn(String) + Send + Sync>> = OnceLock::new();

pub fn navigation_error_ignored(code: isize) -> bool {
    code == -999 || code == 102
}

extern "C-unwind" fn did_fail_navigation(
    _this: *mut AnyObject,
    _cmd: Sel,
    _webview: *mut AnyObject,
    _navigation: *mut AnyObject,
    error: *mut AnyObject,
) {
    if error.is_null() {
        return;
    }
    // SAFETY: WebKit 传入有效 NSError。
    let (code, text) = unsafe {
        let err = &*error;
        let code: isize = msg_send![err, code];
        let text: *mut NSString = msg_send![err, localizedDescription];
        (code, if text.is_null() { String::new() } else { (*text).to_string() })
    };
    if !navigation_error_ignored(code) {
        if let Some(hook) = NAVIGATION_FAILED.get() {
            hook(format!("{code} {text}"));
        }
    }
}

pub fn watch_navigation_failures(window: &tauri::WebviewWindow, hook: impl Fn(String) + Send + Sync + 'static) {
    let _ = NAVIGATION_FAILED.set(Box::new(hook));
    let _ = window.with_webview(|platform| {
        // SAFETY: 主线程操作 WKWebView 与其导航代理。
        unsafe {
            let webview = platform.inner() as *mut AnyObject;
            if webview.is_null() {
                return;
            }
            let delegate: *mut AnyObject = msg_send![&*webview, navigationDelegate];
            if delegate.is_null() {
                return;
            }
            let class = (*delegate).class() as *const AnyClass as *mut AnyClass;
            let imp = std::mem::transmute::<
                extern "C-unwind" fn(*mut AnyObject, Sel, *mut AnyObject, *mut AnyObject, *mut AnyObject),
                Imp,
            >(did_fail_navigation);
            let types = c"v@:@@@".as_ptr();
            ffi::class_addMethod(class, sel!(webView:didFailProvisionalNavigation:withError:), imp, types);
            ffi::class_addMethod(class, sel!(webView:didFailNavigation:withError:), imp, types);
            let _: () = msg_send![&*webview, setNavigationDelegate: delegate];
        }
    });
}

fn make_alert(
    mtm: MainThreadMarker,
    message: &str,
    informative: &str,
    buttons: &[&str],
    default: usize,
) -> Retained<NSAlert> {
    let alert = NSAlert::new(mtm);
    alert.setMessageText(&NSString::from_str(message));
    alert.setInformativeText(&NSString::from_str(informative));
    for (index, title) in buttons.iter().enumerate() {
        let button = alert.addButtonWithTitle(&NSString::from_str(title));
        button.setKeyEquivalent(&NSString::from_str(if index == default { "\r" } else { "" }));
        if index == default {
            let panel = alert.window();
            if let Some(cell) = button.cell().and_then(|c| c.downcast::<NSButtonCell>().ok()) {
                panel.setDefaultButtonCell(Some(&cell));
            }
            panel.setInitialFirstResponder(Some(&button));
        }
    }
    alert
}

fn alert_index(response: isize, count: usize, default: usize) -> usize {
    let index = response - 1000;
    if (0..count as isize).contains(&index) { index as usize } else { default }
}

fn run_sheet(
    window: &tauri::WebviewWindow,
    message: &str,
    informative: &str,
    buttons: &[&str],
    default: usize,
    reply: Reply<usize>,
) {
    let Some(mtm) = MainThreadMarker::new() else {
        reply(default);
        return;
    };
    let alert = make_alert(mtm, message, informative, buttons, default);
    let count = buttons.len();
    let parent = window.ns_window().ok().filter(|ptr| !ptr.is_null());
    let Some(parent) = parent else {
        reply(alert_index(alert.runModal(), count, default));
        return;
    };
    // SAFETY: 主线程上的有效 NSWindow 指针。
    let parent: &NSWindow = unsafe { &*(parent as *const NSWindow) };
    let app = NSApplication::sharedApplication(mtm);
    app.unhide(None);
    if parent.isMiniaturized() {
        parent.deminiaturize(None);
    }
    parent.makeKeyAndOrderFront(None);
    let pending = Cell::new(Some(reply));
    let handler = RcBlock::new(move |response: isize| {
        if let Some(cb) = pending.take() {
            cb(alert_index(response, count, default));
        }
    });
    alert.beginSheetModalForWindow_completionHandler(parent, Some(&handler));
}

pub fn alert(window: &tauri::WebviewWindow, title: &str, message: &str, reply: Reply<()>) {
    run_sheet(window, title, message, &["确定"], 0, Box::new(move |_| reply(())));
}

pub fn confirm(
    window: &tauri::WebviewWindow,
    title: &str,
    message: &str,
    confirm_label: &str,
    reply: Reply<bool>,
) {
    run_sheet(
        window,
        title,
        message,
        &[confirm_label, "取消"],
        1,
        Box::new(move |index| reply(index == 0)),
    );
}

pub fn open_url(url: &str) -> bool {
    Command::new("/usr/bin/open")
        .arg(url)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .status()
        .is_ok_and(|s| s.success())
}

fn is_path_translocated(app: &Path) -> bool {
    app.to_string_lossy().contains("/AppTranslocation/")
}

fn is_readonly_mount(path: &Path) -> bool {
    let Ok(cpath) = std::ffi::CString::new(path.as_os_str().as_encoded_bytes()) else {
        return true;
    };
    let mut stat: libc::statfs = unsafe { std::mem::zeroed() };
    // SAFETY: 有效 CString 与输出缓冲。
    if unsafe { libc::statfs(cpath.as_ptr(), &mut stat) } != 0 {
        return true;
    }
    let fstype = unsafe { std::ffi::CStr::from_ptr(stat.f_fstypename.as_ptr()) }.to_string_lossy();
    (stat.f_flags & libc::MNT_RDONLY as u32) != 0
        || fstype.eq_ignore_ascii_case("cd9660")
        || fstype.eq_ignore_ascii_case("udf")
}

fn is_dir_writable(path: &Path) -> bool {
    let Ok(cpath) = std::ffi::CString::new(path.as_os_str().as_encoded_bytes()) else {
        return false;
    };
    // SAFETY: 有效 CString，检查写权限。
    unsafe { libc::access(cpath.as_ptr(), libc::W_OK) == 0 }
}

pub fn is_read_only_or_translocated(app: &Path) -> bool {
    if is_path_translocated(app) || is_readonly_mount(app) {
        return true;
    }
    let Some(parent) = app.parent() else {
        return true;
    };
    is_readonly_mount(parent) || !is_dir_writable(parent)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn translocated_and_writable_checks_do_not_blanket_reject_volumes() {
        assert!(is_path_translocated(Path::new(
            "/private/var/folders/aa/bb/T/AppTranslocation/1234/d/ReportToWeChat.app"
        )));
        assert!(!is_path_translocated(Path::new("/Volumes/ExternalSSD/ReportToWeChat.app")));

        let dir = tempfile::tempdir().unwrap();
        let app = dir.path().join("ReportToWeChat.app");
        std::fs::create_dir_all(&app).unwrap();
        assert!(!is_read_only_or_translocated(&app));
    }
}
