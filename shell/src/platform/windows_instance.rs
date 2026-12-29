//! Windows 单实例互斥量、更新交接接管与第二实例位置文件路径投递。

use std::{
    path::{Path, PathBuf},
    time::{Duration, Instant, SystemTime, UNIX_EPOCH},
};

use windows::{
    core::HSTRING,
    Win32::{
        Foundation::{CloseHandle, GetLastError, ERROR_ALREADY_EXISTS, HANDLE},
        System::Threading::{
            CreateEventW, CreateMutexW, ReleaseMutex, SetEvent, WaitForMultipleObjects, INFINITE,
        },
    },
};

use crate::identity;

#[derive(Clone, Copy)]
pub(super) struct RawHandle(pub(super) isize);
unsafe impl Send for RawHandle {}
impl RawHandle {
    pub(super) fn get(self) -> HANDLE {
        HANDLE(self.0 as *mut _)
    }
}

pub struct Instance {
    mutex: RawHandle,
    event: RawHandle,
    stop_event: RawHandle,
}

impl Drop for Instance {
    fn drop(&mut self) {
        // SAFETY: 句柄由本模块创建；先唤醒监听线程停止，再释放并关闭单实例互斥量。
        unsafe {
            let _ = SetEvent(self.stop_event.get());
            let _ = ReleaseMutex(self.mutex.get());
            let _ = CloseHandle(self.stop_event.get());
            let _ = CloseHandle(self.event.get());
            let _ = CloseHandle(self.mutex.get());
        }
    }
}

pub enum InstanceAcquire {
    Primary(Instance),
    Activated { delivered: bool },
}

fn try_create_primary_instance() -> Option<Result<Instance, HANDLE>> {
    // SAFETY: 创建会话内命名互斥量、激活事件与内部停止事件。
    unsafe {
        let mutex = CreateMutexW(None, true, &HSTRING::from(identity::WINDOWS_INSTANCE_MUTEX)).ok()?;
        let already = GetLastError() == ERROR_ALREADY_EXISTS;
        let event = CreateEventW(None, false, false, &HSTRING::from(identity::WINDOWS_ACTIVATE_EVENT)).ok()?;
        if already {
            let _ = CloseHandle(mutex);
            return Some(Err(event));
        }
        let Ok(stop_event) = CreateEventW(None, true, false, None) else {
            let _ = ReleaseMutex(mutex);
            let _ = CloseHandle(event);
            let _ = CloseHandle(mutex);
            return None;
        };
        Some(Ok(Instance {
            mutex: RawHandle(mutex.0 as isize),
            event: RawHandle(event.0 as isize),
            stop_event: RawHandle(stop_event.0 as isize),
        }))
    }
}

pub fn acquire_instance(cache_dir: &Path, sources: &[PathBuf]) -> InstanceAcquire {
    match try_create_primary_instance() {
        Some(Ok(inst)) => InstanceAcquire::Primary(inst),
        Some(Err(event)) => {
            let delivered = deliver_sources_and_activate(cache_dir, sources, event);
            unsafe {
                let _ = CloseHandle(event);
            }
            InstanceAcquire::Activated { delivered }
        }
        None => InstanceAcquire::Activated { delivered: false },
    }
}

/// `--update-handoff` 收到父进程确认后等待父进程释放互斥量并接管单实例所有权。
pub fn acquire_instance_with_retry(timeout: Duration) -> Option<Instance> {
    let deadline = Instant::now() + timeout;
    loop {
        match try_create_primary_instance() {
            Some(Ok(inst)) => return Some(inst),
            Some(Err(event)) => unsafe {
                let _ = CloseHandle(event);
            },
            None => {}
        }
        if Instant::now() >= deadline {
            return None;
        }
        std::thread::sleep(Duration::from_millis(50));
    }
}

fn deliver_sources_and_activate(cache_dir: &Path, sources: &[PathBuf], event: HANDLE) -> bool {
    if sources.is_empty() {
        unsafe {
            let _ = SetEvent(event);
        }
        return true;
    }
    let dir = cache_dir.join("pending-open");
    let paths: Vec<String> = sources.iter().map(|p| p.to_string_lossy().into_owned()).collect();
    let Ok(raw) = serde_json::to_vec(&paths) else {
        return false;
    };
    let nanos = SystemTime::now().duration_since(UNIX_EPOCH).map(|d| d.as_nanos()).unwrap_or(0);
    let ticket = dir.join(format!("open-{}-{nanos}.json", std::process::id()));
    if crate::process::publish_ready_file(&ticket, &raw).is_err() {
        return false;
    }
    unsafe {
        let _ = SetEvent(event);
    }
    let deadline = Instant::now() + Duration::from_secs(3);
    while Instant::now() < deadline {
        if !ticket.exists() {
            return true;
        }
        std::thread::sleep(Duration::from_millis(40));
    }
    let _ = std::fs::remove_file(&ticket);
    false
}

pub fn drain_pending_open_paths(cache_dir: &Path) -> Vec<String> {
    let dir = cache_dir.join("pending-open");
    let Ok(entries) = std::fs::read_dir(&dir) else {
        return Vec::new();
    };
    let mut files: Vec<PathBuf> = entries
        .flatten()
        .map(|e| e.path())
        .filter(|p| {
            p.file_name()
                .and_then(|n| n.to_str())
                .is_some_and(|n| n.starts_with("open-") && n.ends_with(".json"))
        })
        .collect();
    files.sort();
    let mut collected = Vec::new();
    for file in files {
        let Ok(meta) = std::fs::symlink_metadata(&file) else { continue };
        if meta.file_type().is_symlink() || !meta.is_file() {
            continue;
        }
        if let Ok(raw) = std::fs::read(&file) {
            if let Ok(paths) = serde_json::from_slice::<Vec<String>>(&raw) {
                collected.extend(paths);
            }
        }
        let _ = std::fs::remove_file(&file);
    }
    collected
}

pub fn listen_activation(instance: &Instance, activate: impl Fn() + Send + 'static) {
    let event = instance.event;
    let stop_event = instance.stop_event;
    std::thread::spawn(move || loop {
        let handles = [event.get(), stop_event.get()];
        // SAFETY: 句柄在 Instance 生命周期内有效，释放前先置位 stop_event。
        let waited = unsafe { WaitForMultipleObjects(&handles, false, INFINITE) }.0;
        if waited != 0 {
            return;
        }
        activate();
    });
}
