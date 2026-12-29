//! 10 MB 轮转文件日志。绝不记录 `--ready-file` 中的 URL 或鉴权令牌。

use std::{
    fs::{self, File, OpenOptions},
    io::{self, Write},
    path::{Path, PathBuf},
    sync::Mutex,
};

use crate::{cli::Platform, layout};

pub const ROTATE_BYTES: u64 = 10 * 1024 * 1024;

pub struct ShellLog {
    platform: Platform,
    path: Mutex<Option<PathBuf>>,
}

impl ShellLog {
    pub fn new(platform: Platform) -> Self {
        Self { platform, path: Mutex::new(None) }
    }

    pub fn set_directory(&self, directory: &Path) {
        let mut guard = self.path.lock().unwrap_or_else(|e| e.into_inner());
        *guard = Some(directory.join(layout::shell_log_name(self.platform)));
    }

    pub fn path(&self) -> Option<PathBuf> {
        self.path.lock().unwrap_or_else(|e| e.into_inner()).clone()
    }

    pub fn log(&self, message: impl AsRef<str>) {
        let safe = redact_sensitive(message.as_ref());
        let line = format_line(self.platform, chrono::Utc::now(), &safe);
        let guard = self.path.lock().unwrap_or_else(|e| e.into_inner());
        match guard.as_deref() {
            Some(path) => {
                if let Err(error) = append(path, &line) {
                    eprint!("界面日志不可用：{error}\n{line}");
                }
            }
            None => eprint!("{line}"),
        }
    }
}

/// 防御性脱敏：即使调用方意外拼入 `token=` 参数，写入前也会替换为 `[REDACTED]`。
pub fn redact_sensitive(input: &str) -> String {
    let mut out = String::with_capacity(input.len());
    let mut rest = input;
    while let Some(idx) = rest.find("token=") {
        out.push_str(&rest[..idx + 6]);
        out.push_str("[REDACTED]");
        let after = &rest[idx + 6..];
        let end = after
            .find(|c: char| c.is_whitespace() || matches!(c, '&' | '#' | '"' | '\'' | ')' | ']'))
            .unwrap_or(after.len());
        rest = &after[end..];
    }
    out.push_str(rest);
    out
}

pub fn format_line(platform: Platform, now: chrono::DateTime<chrono::Utc>, message: &str) -> String {
    match platform {
        Platform::Mac | Platform::Other => format!("{} {message}\n", now.format("%Y-%m-%dT%H:%M:%SZ")),
        Platform::Windows => {
            let local: chrono::DateTime<chrono::Local> = now.into();
            format!("{} {message}\n", local.format("%Y-%m-%d %H:%M:%S%.3f"))
        }
    }
}

pub fn rotate(path: &Path) -> io::Result<()> {
    match fs::metadata(path) {
        Ok(meta) if meta.len() >= ROTATE_BYTES => {
            let previous = PathBuf::from(format!("{}.1", path.display()));
            if previous.exists() {
                fs::remove_file(&previous)?;
            }
            fs::rename(path, previous)
        }
        _ => Ok(()),
    }
}

fn open_append(path: &Path) -> io::Result<File> {
    if let Some(parent) = path.parent() {
        fs::create_dir_all(parent)?;
    }
    rotate(path)?;
    let mut options = OpenOptions::new();
    options.create(true).append(true);
    #[cfg(unix)]
    {
        use std::os::unix::fs::OpenOptionsExt;
        options.mode(0o600);
    }
    options.open(path)
}

pub fn append(path: &Path, line: &str) -> io::Result<()> {
    open_append(path)?.write_all(line.as_bytes())
}

pub fn open_backend_output_or_null(path: &Path) -> io::Result<(File, Option<io::Error>)> {
    match open_append(path) {
        Ok(file) => Ok((file, None)),
        Err(error) => {
            let null_path = if cfg!(windows) { "NUL" } else { "/dev/null" };
            let file = OpenOptions::new()
                .write(true)
                .open(null_path)
                .map_err(|_| io::Error::new(error.kind(), error.to_string()))?;
            Ok((file, Some(error)))
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn redacts_token_query_values() {
        let line = "ready http://127.0.0.1:8123/?token=secret123abc&foo=1 done";
        assert_eq!(redact_sensitive(line), "ready http://127.0.0.1:8123/?token=[REDACTED]&foo=1 done");
        assert_eq!(redact_sensitive("plain message"), "plain message");
    }

    #[test]
    fn rotates_at_ten_megabytes() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("logs/shell.log");
        append(&path, "first\n").unwrap();
        fs::write(&path, vec![b'x'; ROTATE_BYTES as usize]).unwrap();
        append(&path, "second\n").unwrap();
        assert_eq!(fs::read_to_string(&path).unwrap(), "second\n");
        assert_eq!(fs::metadata(dir.path().join("logs/shell.log.1")).unwrap().len(), ROTATE_BYTES);
        #[cfg(unix)]
        {
            use std::os::unix::fs::PermissionsExt;
            assert_eq!(fs::metadata(&path).unwrap().permissions().mode() & 0o777, 0o600);
        }
    }

    #[test]
    fn unusable_backend_log_falls_back_to_null_device() {
        let dir = tempfile::tempdir().unwrap();
        let blocked = dir.path().join("file");
        fs::write(&blocked, b"x").unwrap();
        let (mut file, err) = open_backend_output_or_null(&blocked.join("backend.log")).unwrap();
        assert!(err.is_some());
        file.write_all(b"ok").unwrap();
    }
}
