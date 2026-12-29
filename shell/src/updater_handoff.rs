//! 更新事务绑定（`.tx.json` + `.ready` + `.ack`）、零 TOCTOU 快照复制与 macOS 符号链接安全解压。

use std::{
    fs::{self, File, OpenOptions},
    io::{self, Read, Write},
    path::{Path, PathBuf},
    sync::atomic::{AtomicU64, Ordering},
    time::{Duration, Instant},
};

use serde::{Deserialize, Serialize};

use crate::{cli::HandoffArgs, identity, process, updater_format};

static TX_SEQ: AtomicU64 = AtomicU64::new(1);

pub fn generate_token() -> String {
    let pid = std::process::id();
    let seq = TX_SEQ.fetch_add(1, Ordering::Relaxed);
    let nanos = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_nanos())
        .unwrap_or(0);
    format!("{pid:x}-{nanos:x}-{seq:x}")
}

pub fn sibling_with_suffix(target: &Path, suffix: &str) -> PathBuf {
    let name = target
        .file_name()
        .map(|n| format!("{}{suffix}", n.to_string_lossy()))
        .unwrap_or_else(|| format!("app{suffix}"));
    target.with_file_name(name)
}

pub fn remove_path_if_exists(path: &Path) -> Result<(), String> {
    let Ok(meta) = fs::symlink_metadata(path) else {
        return Ok(());
    };
    if meta.file_type().is_symlink() || meta.is_file() {
        fs::remove_file(path).map_err(|e| format!("清理文件失败：{e}"))
    } else {
        fs::remove_dir_all(path).map_err(|e| format!("清理目录失败：{e}"))
    }
}

/// 独占暂存快照：在任何哈希/格式验证前先复制到本进程独占临时文件，彻底消除 TOCTOU。
pub struct SnapshotGuard {
    path: PathBuf,
}

impl SnapshotGuard {
    pub fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for SnapshotGuard {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.path);
    }
}

pub fn snapshot_artifact(src: &Path, dest_dir: &Path, expected_size: u64) -> Result<SnapshotGuard, String> {
    let mut input = File::open(src).map_err(|e| format!("无法打开待更新安装包：{e}"))?;
    let (dest_path, mut output) = create_exclusive_file(dest_dir, ".r2wx-snapshot-", ".tmp")?;
    let guard = SnapshotGuard { path: dest_path };
    let mut limited = io::Read::by_ref(&mut input).take(expected_size.saturating_add(1));
    let copied = io::copy(&mut limited, &mut output).map_err(|e| format!("创建安装包独占快照失败：{e}"))?;
    output.sync_all().map_err(|e| format!("同步安装包快照失败：{e}"))?;
    if copied != expected_size {
        return Err(format!(
            "安装包体积不匹配（实际 {} 字节，预期 {} 字节）。",
            copied, expected_size
        ));
    }
    Ok(guard)
}

fn create_exclusive_file(dir: &Path, prefix: &str, suffix: &str) -> Result<(PathBuf, File), String> {
    for _ in 0..16 {
        let token = generate_token();
        let candidate = dir.join(format!("{prefix}{token}{suffix}"));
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
            Err(err) => return Err(format!("创建独占临时文件失败：{err}")),
        }
    }
    Err("无法创建唯一独占临时文件。".into())
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
pub struct HandoffTransaction {
    pub token: String,
    pub parent_pid: u32,
    pub target_path: PathBuf,
    pub old_path: PathBuf,
    pub ready_signal: PathBuf,
    pub ack_signal: PathBuf,
}

pub struct PendingTransaction {
    pub tx: HandoffTransaction,
    pub tx_path: PathBuf,
}

impl PendingTransaction {
    pub fn create(target: &Path, old_path: &Path) -> Result<Self, String> {
        let parent = target.parent().ok_or("无法确定应用所在目录。")?;
        let token = generate_token();
        let tx_path = parent.join(format!(".r2wx-handoff-{token}.tx.json"));
        let ready_signal = parent.join(format!(".r2wx-handoff-{token}.ready"));
        let ack_signal = parent.join(format!(".r2wx-handoff-{token}.ack"));
        let tx = HandoffTransaction {
            token,
            parent_pid: std::process::id(),
            target_path: normalize_path(target),
            old_path: normalize_path(old_path),
            ready_signal,
            ack_signal,
        };
        let raw = serde_json::to_vec(&tx).map_err(|e| format!("序列化更新事务失败：{e}"))?;
        let mut opts = OpenOptions::new();
        opts.write(true).create_new(true);
        #[cfg(unix)]
        {
            use std::os::unix::fs::OpenOptionsExt;
            opts.mode(0o600);
        }
        let mut file = opts.open(&tx_path).map_err(|e| format!("写入更新事务失败：{e}"))?;
        file.write_all(&raw)
            .and_then(|()| file.sync_all())
            .map_err(|e| format!("落盘更新事务失败：{e}"))?;
        Ok(Self { tx, tx_path })
    }

    pub fn is_ready_signaled(&self) -> bool {
        read_non_symlink_token(&self.tx.ready_signal).as_deref() == Some(self.tx.token.as_str())
    }

    pub fn write_ack(&self) -> Result<(), String> {
        process::publish_ready_file(&self.tx.ack_signal, self.tx.token.as_bytes())
            .map_err(|e| format!("写入父进程确认信号失败：{e}"))
    }

    pub fn cleanup_all(&self) {
        let _ = fs::remove_file(&self.tx.ready_signal);
        let _ = fs::remove_file(&self.tx.ack_signal);
        let _ = fs::remove_file(&self.tx_path);
    }
}

pub struct ValidatedHandoff {
    pub tx: HandoffTransaction,
    pub tx_path: PathBuf,
    pub expected_old: PathBuf,
}

/// 新版校验 `--update-handoff` 绑定事务与严格同级 `.old` 路径，并原子发布就绪信号。
pub fn publish_handoff_ready(handoff: &HandoffArgs, current_target: &Path) -> Result<ValidatedHandoff, String> {
    let norm_target = normalize_path(current_target);
    let parent = norm_target.parent().ok_or("无法确认当前安装目录。")?;
    let ready_norm = normalize_path(&handoff.ready_signal);
    let ready_name = ready_norm
        .file_name()
        .and_then(|n| n.to_str())
        .ok_or("无效的就绪信号文件名。")?;
    if ready_norm.parent() != Some(parent)
        || !ready_name.starts_with(".r2wx-handoff-")
        || !ready_name.ends_with(".ready")
    {
        return Err("就绪信号文件不在当前应用目录或命名不符合事务格式。".into());
    }
    let stem = ready_name.trim_end_matches(".ready");
    let tx_path = parent.join(format!("{stem}.tx.json"));
    let ack_path = parent.join(format!("{stem}.ack"));
    let tx_meta = fs::symlink_metadata(&tx_path).map_err(|_| "缺少对应的更新事务清单。")?;
    if tx_meta.file_type().is_symlink() || !tx_meta.is_file() {
        return Err("更新事务清单不是普通文件。".into());
    }
    let raw = fs::read(&tx_path).map_err(|e| format!("读取更新事务清单失败：{e}"))?;
    let tx: HandoffTransaction = serde_json::from_slice(&raw).map_err(|e| format!("解析更新事务清单失败：{e}"))?;
    let expected_old = normalize_path(&sibling_with_suffix(&norm_target, ".old"));
    if normalize_path(&handoff.old_path) != expected_old
        || normalize_path(&tx.old_path) != expected_old
        || normalize_path(&tx.target_path) != norm_target
        || normalize_path(&tx.ready_signal) != ready_norm
        || normalize_path(&tx.ack_signal) != ack_path
        || tx.token.trim().is_empty()
    {
        return Err("更新交接参数与当前安装路径或事务清单不匹配，已拒绝清理。".into());
    }
    if fs::symlink_metadata(&expected_old).is_ok_and(|m| m.file_type().is_symlink()) {
        return Err("拒绝删除符号链接形态的 .old 路径。".into());
    }
    process::publish_ready_file(&ready_norm, tx.token.as_bytes())
        .map_err(|e| format!("发布新版就绪信号失败：{e}"))?;
    Ok(ValidatedHandoff { tx, tx_path, expected_old })
}

/// 等待父进程写入 `.ack` 后才执行回调（如接管 Windows 单实例锁）并清理 `.old`。
pub fn finish_handoff_after_ack(
    validated: ValidatedHandoff,
    timeout: Duration,
    on_ack: impl FnOnce(),
) -> bool {
    let deadline = Instant::now() + timeout;
    let acked = loop {
        if read_non_symlink_token(&validated.tx.ack_signal).as_deref() == Some(validated.tx.token.as_str()) {
            break true;
        }
        if Instant::now() >= deadline {
            break false;
        }
        std::thread::sleep(Duration::from_millis(50));
    };
    if !acked {
        return false;
    }
    on_ack();
    for _ in 0..30 {
        let symlink = fs::symlink_metadata(&validated.expected_old).is_ok_and(|m| m.file_type().is_symlink());
        if symlink {
            break;
        }
        if !validated.expected_old.exists() || remove_path_if_exists(&validated.expected_old).is_ok() {
            break;
        }
        std::thread::sleep(Duration::from_millis(300));
    }
    let _ = fs::remove_file(&validated.tx.ack_signal);
    let _ = fs::remove_file(&validated.tx_path);
    true
}

fn read_non_symlink_token(path: &Path) -> Option<String> {
    let meta = fs::symlink_metadata(path).ok()?;
    if meta.file_type().is_symlink() || !meta.is_file() || meta.len() > 256 {
        return None;
    }
    fs::read_to_string(path).ok().map(|s| s.trim().to_string())
}

fn normalize_path(path: &Path) -> PathBuf {
    if let Ok(canon) = fs::canonicalize(path) {
        return canon;
    }
    if let (Some(parent), Some(name)) = (path.parent(), path.file_name()) {
        if let Ok(canon_parent) = fs::canonicalize(parent) {
            return canon_parent.join(name);
        }
    }
    path.to_path_buf()
}

/// 从 macOS `.zip` 更新包解压单一 `.app` 到同卷暂存目录，忠实还原包内合法相对符号链接。
pub fn extract_macos_app_bundle(zip_path: &Path, target_parent: &Path) -> Result<PathBuf, String> {
    let token = generate_token();
    let staging = target_parent.join(format!(".r2wx-stage-{token}"));
    fs::create_dir_all(&staging).map_err(|e| format!("创建暂存目录失败：{e}"))?;
    let outcome = extract_macos_entries(zip_path, &staging, target_parent, &token);
    if outcome.is_err() {
        let _ = remove_path_if_exists(&staging);
    }
    outcome
}

fn extract_macos_entries(
    zip_path: &Path,
    staging: &Path,
    target_parent: &Path,
    token: &str,
) -> Result<PathBuf, String> {
    let file = File::open(zip_path).map_err(|e| format!("打开更新包失败：{e}"))?;
    let mut archive = zip::ZipArchive::new(file).map_err(|e| format!("解压更新包失败：{e}"))?;
    let mut app_name: Option<String> = None;
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 ZIP 条目失败：{e}"))?;
        let rel = entry.name().to_string();
        if rel.starts_with('/') || rel.contains('\\') || rel.split('/').any(|p| p == "..") {
            return Err("更新包包含非法路径。".into());
        }
        let top = rel.split('/').next().unwrap_or_default().to_string();
        if !top.ends_with(".app") {
            return Err(format!("更新包包含非 .app 条目：{top}"));
        }
        if app_name.is_none() {
            app_name = Some(top.clone());
        } else if app_name.as_deref() != Some(top.as_str()) {
            return Err("更新包包含多个 .app 目录。".into());
        }
        extract_single_mac_entry(&mut entry, staging, &rel, &top)?;
    }
    let name = app_name.ok_or("更新包中未找到 .app 目录。")?;
    let extracted_app = staging.join(&name);
    verify_extracted_mac_executables(&extracted_app)?;
    let staged_app = target_parent.join(format!(".r2wx-new-{token}.app"));
    fs::rename(&extracted_app, &staged_app).map_err(|e| format!("移动新版本包失败：{e}"))?;
    let _ = fs::remove_dir_all(staging);
    Ok(staged_app)
}

fn extract_single_mac_entry<R: Read>(
    entry: &mut zip::read::ZipFile<'_, R>,
    staging: &Path,
    rel: &str,
    app_root: &str,
) -> Result<(), String> {
    let dest = staging.join(rel);
    if entry.is_dir() {
        return fs::create_dir_all(&dest).map_err(|e| format!("创建目录失败：{e}"));
    }
    if let Some(parent) = dest.parent() {
        fs::create_dir_all(parent).map_err(|e| format!("创建目录失败：{e}"))?;
    }
    if updater_format::is_zip_symlink(entry.unix_mode()) {
        let mut target_buf = Vec::new();
        entry
            .take(4097)
            .read_to_end(&mut target_buf)
            .map_err(|e| format!("读取符号链接目标失败：{e}"))?;
        let target_str = std::str::from_utf8(&target_buf).map_err(|_| "符号链接目标不是有效 UTF-8。")?;
        updater_format::resolve_relative_zip_link(rel, target_str, app_root)?;
        #[cfg(unix)]
        {
            std::os::unix::fs::symlink(target_str, &dest).map_err(|e| format!("还原符号链接失败：{e}"))?;
            return Ok(());
        }
        #[cfg(not(unix))]
        return Err("非 Unix 平台不支持还原 macOS 符号链接。".into());
    }
    let mut out = File::create(&dest).map_err(|e| format!("写出文件失败：{e}"))?;
    io::copy(entry, &mut out).map_err(|e| format!("写入文件失败：{e}"))?;
    #[cfg(unix)]
    if let Some(mode) = entry.unix_mode() {
        use std::os::unix::fs::PermissionsExt;
        let _ = fs::set_permissions(&dest, fs::Permissions::from_mode(mode & 0o7777));
    }
    Ok(())
}

fn verify_extracted_mac_executables(app: &Path) -> Result<(), String> {
    let canon_app = fs::canonicalize(app).map_err(|e| format!("规范化新版本目录失败：{e}"))?;
    for rel in [
        format!("Contents/MacOS/{}", identity::APP_PRODUCT_NAME),
        "Contents/Resources/python/bin/python3".to_string(),
    ] {
        let path = app.join(&rel);
        let resolved = fs::canonicalize(&path).map_err(|e| format!("缺少或无效的关键可执行文件 {rel}：{e}"))?;
        if !resolved.starts_with(&canon_app) || !resolved.is_file() {
            return Err(format!("关键可执行文件越界或无效：{rel}"));
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn handoff_does_not_delete_old_without_parent_ack() {
        let dir = tempfile::tempdir().unwrap();
        let target = dir.path().join("dwss-official-account.exe");
        let old = sibling_with_suffix(&target, ".old");
        fs::write(&target, b"new").unwrap();
        fs::write(&old, b"backup").unwrap();

        let tx = PendingTransaction::create(&target, &old).unwrap();
        let handoff = HandoffArgs {
            ready_signal: tx.tx.ready_signal.clone(),
            old_path: old.clone(),
        };
        let validated = publish_handoff_ready(&handoff, &target).unwrap();
        assert!(tx.is_ready_signaled());

        // Without parent ack, old backup MUST remain untouched.
        let mut ack_cb_ran = false;
        let acked = finish_handoff_after_ack(validated, Duration::from_millis(60), || ack_cb_ran = true);
        assert!(!acked);
        assert!(!ack_cb_ran);
        assert!(old.is_file());

        // Once parent writes ack, callback runs and old backup is removed.
        let validated2 = publish_handoff_ready(&handoff, &target).unwrap();
        tx.write_ack().unwrap();
        let acked2 = finish_handoff_after_ack(validated2, Duration::from_millis(200), || ack_cb_ran = true);
        assert!(acked2);
        assert!(ack_cb_ran);
        assert!(!old.exists());
    }

    #[test]
    fn snapshot_isolates_bytes_from_subsequent_source_tampering() {
        let dir = tempfile::tempdir().unwrap();
        let src = dir.path().join("staged.bin");
        fs::write(&src, b"verified-bytes").unwrap();
        let snap = snapshot_artifact(&src, dir.path(), 14).unwrap();
        fs::write(&src, b"tampered-bytes").unwrap();
        assert_eq!(fs::read(snap.path()).unwrap(), b"verified-bytes");
        let snap_path = snap.path().to_path_buf();
        drop(snap);
        assert!(!snap_path.exists());
    }
}
