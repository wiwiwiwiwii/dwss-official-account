//! Trait 抽象的自更新器：Ed25519 验签 → 独占快照零 TOCTOU 复验 → 原子空闲停机 →
//! 事务绑定同卷 `.old` 替换 → `--update-handoff` 双向握手与 120 秒超时安全回滚。

use std::{
    fs,
    path::{Path, PathBuf},
    time::{Duration, Instant},
};

use serde::Deserialize;

use crate::{
    cli::{HandoffArgs, Platform},
    updater_format,
    updater_handoff::{self, PendingTransaction},
    updater_verify::{self, PlatformAsset},
};

pub use crate::updater_handoff::{
    extract_macos_app_bundle, finish_handoff_after_ack, publish_handoff_ready, remove_path_if_exists,
    sibling_with_suffix, ValidatedHandoff,
};

pub const DEFAULT_HANDOFF_TIMEOUT: Duration = Duration::from_secs(120);
pub const DEFAULT_POLL_INTERVAL: Duration = Duration::from_millis(200);
pub const DEFAULT_KILL_TIMEOUT: Duration = Duration::from_secs(5);

#[derive(Debug, Clone, Deserialize)]
pub struct ApplyUpdateRequest {
    pub staged_artifact_path: String,
    pub manifest_json: String,
    pub signature_text: String,
    #[serde(default)]
    pub expected_tag: String,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ApplyOutcome {
    /// 新版已就绪并接管；当前旧外壳应立即正常退出。
    Updated,
    /// 验签失败、缺本平台资产、目标只读或 App Translocation：回退打开 Release 页，不改动现有安装。
    FallbackToReleasePage(String),
}

pub trait LaunchedProcess {
    fn try_exited(&mut self) -> Option<i32>;
    fn terminate_and_wait(&mut self, timeout: Duration) -> Result<(), String>;
}

pub trait UpdateHost {
    fn pubkey_b64(&self) -> &str;
    fn current_version(&self) -> &str;
    fn platform(&self) -> Platform;
    fn current_target(&self) -> Result<PathBuf, String>;
    fn check_writable_target(&self, target: &Path) -> Result<(), String>;
    fn is_backend_busy(&self) -> Result<bool, String>;
    fn shutdown_backend(&self) -> Result<(), String>;
    fn stage_replacement(&self, artifact: &Path, target_parent: &Path, asset: &PlatformAsset) -> Result<PathBuf, String>;
    fn launch_with_handoff(
        &self,
        target: &Path,
        ready_signal: &Path,
        old_path: &Path,
    ) -> Result<Box<dyn LaunchedProcess>, String>;
    fn launch_rollback(&self, target: &Path) -> Result<(), String>;

    fn release_single_instance(&self) {}

    fn handoff_timeout(&self) -> Duration {
        DEFAULT_HANDOFF_TIMEOUT
    }

    fn poll_interval(&self) -> Duration {
        DEFAULT_POLL_INTERVAL
    }

    fn kill_timeout(&self) -> Duration {
        DEFAULT_KILL_TIMEOUT
    }
}

pub fn apply_update(req: &ApplyUpdateRequest, host: &dyn UpdateHost) -> Result<ApplyOutcome, String> {
    let manifest = match updater_verify::verify_manifest_signature(
        req.manifest_json.as_bytes(),
        &req.signature_text,
        host.pubkey_b64(),
    ) {
        Ok(m) => m,
        Err(reason) => return Ok(ApplyOutcome::FallbackToReleasePage(reason)),
    };
    let asset = match updater_verify::select_and_check_asset(
        &manifest,
        host.current_version(),
        &req.expected_tag,
        host.platform(),
    ) {
        Ok(a) => a,
        Err(reason) => return Ok(ApplyOutcome::FallbackToReleasePage(reason)),
    };
    let target = match host.current_target() {
        Ok(path) => path,
        Err(reason) => return Ok(ApplyOutcome::FallbackToReleasePage(reason)),
    };
    if let Err(reason) = host.check_writable_target(&target) {
        return Ok(ApplyOutcome::FallbackToReleasePage(reason));
    }
    let parent = target.parent().ok_or("无法确定应用所在目录。")?;
    let snapshot = updater_handoff::snapshot_artifact(Path::new(&req.staged_artifact_path), parent, asset.size_bytes)?;
    updater_verify::verify_artifact(snapshot.path(), asset, host.platform(), &manifest.version)?;
    if host.is_backend_busy()? {
        return Err("当前有正在进行的转换任务，请完成后再更新。".into());
    }
    perform_swap_and_handoff(snapshot.path(), asset, &target, host)
}

fn prepare_old_slot(old_path: &Path, platform: Platform) -> Result<(), String> {
    if fs::symlink_metadata(old_path).is_err() {
        return Ok(());
    }
    if !updater_format::is_owned_backup(old_path, platform) {
        return Err("目标目录已存在非本应用的 .old 文件或目录，已中止更新以避免误删。".into());
    }
    remove_path_if_exists(old_path)
}

fn perform_swap_and_handoff(
    snapshot: &Path,
    asset: &PlatformAsset,
    target: &Path,
    host: &dyn UpdateHost,
) -> Result<ApplyOutcome, String> {
    let parent = target.parent().ok_or("无法确定应用所在目录。")?;
    let old_path = sibling_with_suffix(target, ".old");
    prepare_old_slot(&old_path, host.platform())?;
    let staged = host.stage_replacement(snapshot, parent, asset)?;
    let tx = match PendingTransaction::create(target, &old_path) {
        Ok(tx) => tx,
        Err(err) => {
            let _ = remove_path_if_exists(&staged);
            return Err(err);
        }
    };
    if let Err(err) = host.shutdown_backend() {
        tx.cleanup_all();
        let _ = remove_path_if_exists(&staged);
        return Err(err);
    }
    if let Err(err) = swap_in(target, &old_path, &staged) {
        tx.cleanup_all();
        let _ = remove_path_if_exists(&staged);
        return Err(restart_after_swap_failure(target, host, err));
    }
    match launch_and_wait(target, &tx, host) {
        Ok(()) => {
            host.release_single_instance();
            tx.write_ack()?;
            let _ = fs::remove_file(&tx.tx.ready_signal);
            Ok(ApplyOutcome::Updated)
        }
        Err(WaitFailure::KillFailed(reason)) => {
            Err(format!("新版启动超时且无法确认新进程退出，已停止回滚以避免文件损坏：{reason}"))
        }
        Err(WaitFailure::NeedRollback(reason)) => rollback_swap(target, &old_path, &tx, host, &reason),
    }
}

fn restart_after_swap_failure(target: &Path, host: &dyn UpdateHost, swap_err: String) -> String {
    host.release_single_instance();
    match host.launch_rollback(target) {
        Ok(()) => format!("替换新版本失败，已恢复并重启旧版：{swap_err}"),
        Err(restart_err) => format!("替换新版本失败（{swap_err}），且重启旧版失败：{restart_err}"),
    }
}

fn swap_in(target: &Path, old_path: &Path, staged: &Path) -> Result<(), String> {
    fs::rename(target, old_path).map_err(|e| format!("无法移走旧版本：{e}"))?;
    if let Err(err) = fs::rename(staged, target) {
        if let Err(restore_err) = fs::rename(old_path, target) {
            return Err(format!("无法放入新版本（{err}），且还原旧版文件名失败（{restore_err}）"));
        }
        return Err(format!("无法放入新版本：{err}"));
    }
    Ok(())
}

enum WaitFailure {
    NeedRollback(String),
    KillFailed(String),
}

fn launch_and_wait(target: &Path, tx: &PendingTransaction, host: &dyn UpdateHost) -> Result<(), WaitFailure> {
    let mut child = host
        .launch_with_handoff(target, &tx.tx.ready_signal, &tx.tx.old_path)
        .map_err(WaitFailure::NeedRollback)?;
    let deadline = Instant::now() + host.handoff_timeout();
    let step = host.poll_interval();
    loop {
        if tx.is_ready_signaled() {
            return Ok(());
        }
        if let Some(code) = child.try_exited() {
            return Err(WaitFailure::NeedRollback(format!("新版本进程提前退出（退出码 {code}）")));
        }
        if Instant::now() >= deadline {
            break;
        }
        std::thread::sleep(step);
    }
    if tx.is_ready_signaled() {
        return Ok(());
    }
    if let Err(kill_err) = child.terminate_and_wait(host.kill_timeout()) {
        return Err(WaitFailure::KillFailed(kill_err));
    }
    Err(WaitFailure::NeedRollback("等待新版本就绪信号超时".into()))
}

fn rollback_swap(
    target: &Path,
    old_path: &Path,
    tx: &PendingTransaction,
    host: &dyn UpdateHost,
    reason: &str,
) -> Result<ApplyOutcome, String> {
    let parent = target.parent().ok_or("无法确认应用目录。")?;
    let failed_slot = parent.join(format!(".r2wx-failed-{}", tx.tx.token));
    fs::rename(target, &failed_slot).map_err(|e| format!("回滚暂存失败新版失败：{e}"))?;
    if let Err(err) = fs::rename(old_path, target) {
        let _ = fs::rename(&failed_slot, target);
        return Err(format!("回滚重命名旧版失败（已保留现有文件）：{err}"));
    }
    let _ = remove_path_if_exists(&failed_slot);
    tx.cleanup_all();
    host.release_single_instance();
    match host.launch_rollback(target) {
        Ok(()) => Err(format!("新版启动失败，已自动回滚旧版：{reason}")),
        Err(restart_err) => Err(format!("新版启动失败（{reason}），已还原旧版文件但重启失败：{restart_err}")),
    }
}

/// 新版在 `--update-handoff` 启动且后端就绪后调用：先校验事务并发布就绪信号，再在后台等待父进程确认后清理 `.old`。
pub fn complete_handoff(
    handoff: &HandoffArgs,
    current_target: &Path,
    on_ack: impl FnOnce() + Send + 'static,
) -> Result<(), String> {
    let validated = publish_handoff_ready(handoff, current_target)?;
    std::thread::spawn(move || {
        let _ = finish_handoff_after_ack(validated, Duration::from_secs(60), on_ack);
    });
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::sync::{
        atomic::{AtomicBool, Ordering},
        Arc,
    };

    const TEST_PUBKEY_B64: &str = "RWRURVNUAAAAAVNH1GUmajZqqqIWRRFanihzMoQtTaL/8iY1tFcUGDTF";
    const TEST_MANIFEST: &str = r#"{"version":"v4.1.0","tag":"v4.1.0","notes":"test release","published_at":"2026-12-27T00:00:00Z","assets":{"macos-arm64":{"filename":"dwss-official-account-v4.1.0-macos-arm64.zip","url":"https://github.com/wiwiwiwiwii/dwss-official-account/releases/download/v4.1.0/dwss-official-account-v4.1.0-macos-arm64.zip","sha256":"2eee64c6711d8ffa33286cc0bb4663e2de39ee8cc4ecd3d3596ff547450f7a1f","size_bytes":1593},"windows-x64":{"filename":"dwss-official-account.exe","url":"https://github.com/wiwiwiwiwii/dwss-official-account/releases/download/v4.1.0/dwss-official-account.exe","sha256":"e7abaa8455288e64c7970678922bed7de6be7da1ad3c76467fdf000c6fe10eeb","size_bytes":1904}}}"#;
    const TEST_SIG: &str = "untrusted comment: signature from r2wx test key\nRURURVNUAAAAAWduPy2RpE9gqwMnTi9d8sSUmBoZxgfUWtyWNvpYbr3oFuoE8kWIX++7qMy6uFpDju8uzJrVe+KfSzgAMef0DwY=\ntrusted comment: timestamp:1798329600\tfile:update-manifest.json\nhpCf8G/vB/51ymbab1sV5exqrWIkcpsL6phSZd6SllX2vQqqu9fuGHNLFTtxsihMSrONszNFOjz3PQuhSaU9CQ==\n";
    #[cfg(unix)]
    const MAC_ZIP_B64: &str = "UEsDBBQAAAAAAAAAm13XdArGbwEAAG8BAAAmAAAAUmVwb3J0VG9XZUNoYXQuYXBwL0NvbnRlbnRzL0luZm8ucGxpc3Q8P3htbCB2ZXJzaW9uPSIxLjAiIGVuY29kaW5nPSJVVEYtOCI/Pgo8IURPQ1RZUEUgcGxpc3QgUFVCTElDICItLy9BcHBsZS8vRFREIFBMSVNUIDEuMC8vRU4iICJodHRwOi8vd3d3LmFwcGxlLmNvbS9EVERzL1Byb3BlcnR5TGlzdC0xLjAuZHRkIj4KPHBsaXN0IHZlcnNpb249IjEuMCI+PGRpY3Q+CjxrZXk+Q0ZCdW5kbGVJZGVudGlmaWVyPC9rZXk+PHN0cmluZz5sb2NhbC5kd3NzLnJlcG9ydC10by13ZWNoYXQ8L3N0cmluZz4KPGtleT5DRkJ1bmRsZUV4ZWN1dGFibGU8L2tleT48c3RyaW5nPlJlcG9ydFRvV2VDaGF0PC9zdHJpbmc+CjxrZXk+UjJXWFZlcnNpb248L2tleT48c3RyaW5nPnY0LjEuMDwvc3RyaW5nPgo8L2RpY3Q+PC9wbGlzdD4KUEsDBBQAAAAAAAAAm1153nviIAAAACAAAAAwAAAAUmVwb3J0VG9XZUNoYXQuYXBwL0NvbnRlbnRzL01hY09TL1JlcG9ydFRvV2VDaGF0z/rt/gwAAAEAAAAAAgAAAAAAAAAAAAAAAAAAAAAAAABQSwMEFAAAAAAAAACbXeUSrHMRAAAAEQAAADIAAABSZXBvcnRUb1dlQ2hhdC5hcHAvQ29udGVudHMvUmVzb3VyY2VzL2J1bmRsZWQuanNvbnsiYnVuZGxlZCI6dHJ1ZX0KUEsDBBQAAAAAAAAAm1153nviIAAAACAAAAA7AAAAUmVwb3J0VG9XZUNoYXQuYXBwL0NvbnRlbnRzL1Jlc291cmNlcy9weXRob24vYmluL3B5dGhvbjMuMTLP+u3+DAAAAQAAAAACAAAAAAAAAAAAAAAAAAAAAAAAAFBLAwQUAAAAAAAAAJtdvBvn2AoAAAAKAAAAOAAAAFJlcG9ydFRvV2VDaGF0LmFwcC9Db250ZW50cy9SZXNvdXJjZXMvcHl0aG9uL2Jpbi9weXRob24zcHl0aG9uMy4xMlBLAwQUAAAAAAAAAJtdev2yJREAAAARAAAARQAAAFJlcG9ydFRvV2VDaGF0LmFwcC9Db250ZW50cy9SZXNvdXJjZXMvYXBwL3JlcG9ydF90b193ZWNoYXQvYXBwL2NsaS5weWRlZiBtYWluKCk6IHBhc3MKUEsBAhQDFAAAAAAAAACbXdd0CsZvAQAAbwEAACYAAAAAAAAAAAAAAKSBAAAAAFJlcG9ydFRvV2VDaGF0LmFwcC9Db250ZW50cy9JbmZvLnBsaXN0UEsBAhQDFAAAAAAAAACbXXnee+IgAAAAIAAAADAAAAAAAAAAAAAAAO2BswEAAFJlcG9ydFRvV2VDaGF0LmFwcC9Db250ZW50cy9NYWNPUy9SZXBvcnRUb1dlQ2hhdFBLAQIUAxQAAAAAAAAAm13lEqxzEQAAABEAAAAyAAAAAAAAAAAAAACkgSECAABSZXBvcnRUb1dlQ2hhdC5hcHAvQ29udGVudHMvUmVzb3VyY2VzL2J1bmRsZWQuanNvblBLAQIUAxQAAAAAAAAAm1153nviIAAAACAAAAA7AAAAAAAAAAAAAADtgYICAABSZXBvcnRUb1dlQ2hhdC5hcHAvQ29udGVudHMvUmVzb3VyY2VzL3B5dGhvbi9iaW4vcHl0aG9uMy4xMlBLAQIUAxQAAAAAAAAAm128G+fYCgAAAAoAAAA4AAAAAAAAAAAAAAD/ofsCAABSZXBvcnRUb1dlQ2hhdC5hcHAvQ29udGVudHMvUmVzb3VyY2VzL3B5dGhvbi9iaW4vcHl0aG9uM1BLAQIUAxQAAAAAAAAAm116/bIlEQAAABEAAABFAAAAAAAAAAAAAACkgVsDAABSZXBvcnRUb1dlQ2hhdC5hcHAvQ29udGVudHMvUmVzb3VyY2VzL2FwcC9yZXBvcnRfdG9fd2VjaGF0L2FwcC9jbGkucHlQSwUGAAAAAAYABgBUAgAAzwMAAAAA";
    const WIN_EXE_B64: &str = "TVoAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAQAAAAFBFAABkhgAAAAAAAAAAAAAAAAAAEAAAAAsCAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAABSMldYX1NIRUxMX1ZFUlNJT049djQuMS4wAFBLAwQUAAAAAAAAAJtdkaI/RwIAAAACAAAAEQAAAHB5dGhvbi9weXRob24uZXhlcHlQSwMEFAAAAAAAAACbXWKXLJsDAAAAAwAAABIAAABweXRob24vcHl0aG9udy5leGVweXdQSwMEFAAAAAAAAACbXTaz0z0DAAAAAwAAABQAAABweXRob24vcHl0aG9uMzEyLmRsbGRsbFBLAwQUAAAAAAAAAJtdRpUdQgMAAAADAAAAFAAAAHB5dGhvbi9weXRob24zMTIuemlwemlwUEsDBBQAAAAAAAAAm11H3dx5AgAAAAIAAAAUAAAAcmVzb3VyY2VzL2FwcC9hcHAucHlva1BLAwQUAAAAAAAAAJtdR93ceQIAAAACAAAAKQAAAHJlc291cmNlcy9hcHAvcmVwb3J0X3RvX3dlY2hhdC9hcHAvY2xpLnB5b2tQSwMEFAAAAAAAAACbXaJuQDv5AgAA+QIAAB4AAAByZXNvdXJjZXMvYnVuZGxlLW1hbmlmZXN0Lmpzb257Im5hbWUiOiJSZXBvcnRUb1dlQ2hhdCIsInZlcnNpb24iOiJ2NC4xLjAiLCJwbGF0Zm9ybSI6IndpbmRvd3MteDY0IiwiZmlsZXMiOnsicHl0aG9uL3B5dGhvbi5leGUiOnsiYnl0ZXMiOjIsInNoYTI1NiI6IjZlNDkxYzAyODgyYWMzNmUzYmNhYWFjNGQxNTFkNGIyNzkzMTM1ZDQ0ODJhZGYyMjdiMWI3MzBjZGQ5MGI0NmQifSwicHl0aG9uL3B5dGhvbncuZXhlIjp7ImJ5dGVzIjozLCJzaGEyNTYiOiIwYWE1N2JjZjg2MDllNTk3MWIwNzAwN2EyMzdiYjY4ZTFmNDAxMjRjZTRlMTQwYWI2N2I5ZDE3MmRhNTdiMjAzIn0sInB5dGhvbi9weXRob24zMTIuZGxsIjp7ImJ5dGVzIjozLCJzaGEyNTYiOiIwMzQzYjEzNzA4Y2Q1MmQzM2VjYmIxMDQzYjVhZTE0NWU3M2E1MzJiZGNjZjdkZTY5MjVkYjVjY2U2MDU0ZmQzIn0sInB5dGhvbi9weXRob24zMTIuemlwIjp7ImJ5dGVzIjozLCJzaGEyNTYiOiI0YTcwZmU5YWE2NDM2ZTAyYzJkZWEzNDBmYmQxZTM1MmU0ZWYyZDhjZTZjYTUyYWQyNWQ0Yjk1NDcxZmM4YmYyIn0sInJlc291cmNlcy9hcHAvYXBwLnB5Ijp7ImJ5dGVzIjoyLCJzaGEyNTYiOiIyNjg5MzY3YjIwNWMxNmNlMzJlZDQyMDA5NDJiOGI4YjFlMjYyZGZjNzBkOWJjOWZiYzc3YzQ5Njk5YTRmMWRmIn0sInJlc291cmNlcy9hcHAvcmVwb3J0X3RvX3dlY2hhdC9hcHAvY2xpLnB5Ijp7ImJ5dGVzIjoyLCJzaGEyNTYiOiIyNjg5MzY3YjIwNWMxNmNlMzJlZDQyMDA5NDJiOGI4YjFlMjYyZGZjNzBkOWJjOWZiYzc3YzQ5Njk5YTRmMWRmIn19fVBLAQIUAxQAAAAAAAAAm12Roj9HAgAAAAIAAAARAAAAAAAAAAAAAACAAQAAAABweXRob24vcHl0aG9uLmV4ZVBLAQIUAxQAAAAAAAAAm11ilyybAwAAAAMAAAASAAAAAAAAAAAAAACAATEAAABweXRob24vcHl0aG9udy5leGVQSwECFAMUAAAAAAAAAJtdNrPTPQMAAAADAAAAFAAAAAAAAAAAAAAAgAFkAAAAcHl0aG9uL3B5dGhvbjMxMi5kbGxQSwECFAMUAAAAAAAAAJtdRpUdQgMAAAADAAAAFAAAAAAAAAAAAAAAgAGZAAAAcHl0aG9uL3B5dGhvbjMxMi56aXBQSwECFAMUAAAAAAAAAJtdR93ceQIAAAACAAAAFAAAAAAAAAAAAAAAgAHOAAAAcmVzb3VyY2VzL2FwcC9hcHAucHlQSwECFAMUAAAAAAAAAJtdR93ceQIAAAACAAAAKQAAAAAAAAAAAAAAgAECAQAAcmVzb3VyY2VzL2FwcC9yZXBvcnRfdG9fd2VjaGF0L2FwcC9jbGkucHlQSwECFAMUAAAAAAAAAJtdom5AO/kCAAD5AgAAHgAAAAAAAAAAAAAAgAFLAQAAcmVzb3VyY2VzL2J1bmRsZS1tYW5pZmVzdC5qc29uUEsFBgAAAAAHAAcA6AEAAIAEAAAAAFIyV1gwMDAxmgAAAAAAAAB+BgAAAAAAAPfaiLouOz0eyKPl31yBPi24tBMsNc7liJFEKH18lZqbff2cSWRPNnz0O5HX8wN43eLDt26fncfrcgbXOcJ31mA=";

    fn b64_decode(input: &str) -> Vec<u8> {
        let mut out = Vec::new();
        let (mut buf, mut bits) = (0u32, 0u8);
        for b in input.bytes() {
            let val = match b {
                b'A'..=b'Z' => b - b'A',
                b'a'..=b'z' => b - b'a' + 26,
                b'0'..=b'9' => b - b'0' + 52,
                b'+' => 62,
                b'/' => 63,
                b'=' => break,
                _ => continue,
            };
            buf = (buf << 6) | val as u32;
            bits += 6;
            if bits >= 8 {
                bits -= 8;
                out.push((buf >> bits) as u8);
            }
        }
        out
    }

    struct FakeProcess {
        killed: Arc<AtomicBool>,
        kill_fail: bool,
    }

    impl LaunchedProcess for FakeProcess {
        fn try_exited(&mut self) -> Option<i32> {
            None
        }
        fn terminate_and_wait(&mut self, _: Duration) -> Result<(), String> {
            self.killed.store(true, Ordering::SeqCst);
            if self.kill_fail { Err("kill denied".into()) } else { Ok(()) }
        }
    }

    struct MockHost {
        platform: Platform,
        target: PathBuf,
        write_ready: bool,
        kill_fail: bool,
        rollback_fail: bool,
        killed: Arc<AtomicBool>,
        rolled_back: Arc<AtomicBool>,
        shutdown_called: Arc<AtomicBool>,
        released_instance: Arc<AtomicBool>,
        acked: Arc<AtomicBool>,
    }

    impl MockHost {
        fn new(platform: Platform, target: PathBuf, write_ready: bool) -> Self {
            Self {
                platform,
                target,
                write_ready,
                kill_fail: false,
                rollback_fail: false,
                killed: Arc::new(AtomicBool::new(false)),
                rolled_back: Arc::new(AtomicBool::new(false)),
                shutdown_called: Arc::new(AtomicBool::new(false)),
                released_instance: Arc::new(AtomicBool::new(false)),
                acked: Arc::new(AtomicBool::new(false)),
            }
        }
    }

    impl UpdateHost for MockHost {
        fn pubkey_b64(&self) -> &str { TEST_PUBKEY_B64 }
        fn current_version(&self) -> &str { "v4.0.0 beta 1" }
        fn platform(&self) -> Platform { self.platform }
        fn current_target(&self) -> Result<PathBuf, String> { Ok(self.target.clone()) }
        fn check_writable_target(&self, _: &Path) -> Result<(), String> { Ok(()) }
        fn is_backend_busy(&self) -> Result<bool, String> { Ok(false) }
        fn shutdown_backend(&self) -> Result<(), String> {
            self.shutdown_called.store(true, Ordering::SeqCst);
            Ok(())
        }
        fn stage_replacement(&self, artifact: &Path, parent: &Path, _: &PlatformAsset) -> Result<PathBuf, String> {
            match self.platform {
                Platform::Mac => extract_macos_app_bundle(artifact, parent),
                Platform::Windows => {
                    let staged = parent.join("new.exe.staged");
                    fs::copy(artifact, &staged).map_err(|e| e.to_string())?;
                    Ok(staged)
                }
                Platform::Other => Err("unsupported".into()),
            }
        }
        fn launch_with_handoff(
            &self,
            target: &Path,
            ready_signal: &Path,
            old_path: &Path,
        ) -> Result<Box<dyn LaunchedProcess>, String> {
            if self.write_ready {
                let acked = self.acked.clone();
                complete_handoff(
                    &HandoffArgs { ready_signal: ready_signal.to_path_buf(), old_path: old_path.to_path_buf() },
                    target,
                    move || acked.store(true, Ordering::SeqCst),
                )?;
            }
            Ok(Box::new(FakeProcess { killed: self.killed.clone(), kill_fail: self.kill_fail }))
        }
        fn launch_rollback(&self, _: &Path) -> Result<(), String> {
            if self.rollback_fail {
                return Err("spawn failed".into());
            }
            self.rolled_back.store(true, Ordering::SeqCst);
            Ok(())
        }
        fn release_single_instance(&self) {
            self.released_instance.store(true, Ordering::SeqCst);
        }
        fn handoff_timeout(&self) -> Duration { Duration::from_millis(80) }
        fn poll_interval(&self) -> Duration { Duration::from_millis(10) }
    }

    #[test]
    fn path_1_update_succeeds_with_real_headers_and_symlinks() {
        let dir = tempfile::tempdir().unwrap();
        let base_req = ApplyUpdateRequest {
            staged_artifact_path: String::new(),
            manifest_json: TEST_MANIFEST.into(),
            signature_text: TEST_SIG.into(),
            expected_tag: "v4.1.0".into(),
        };

        #[cfg(unix)]
        {
            let target_app = dir.path().join("ReportToWeChat.app");
            fs::create_dir_all(target_app.join("Contents")).unwrap();
            fs::write(target_app.join("Contents/old"), b"v4.0").unwrap();
            let artifact = dir.path().join("update.zip");
            fs::write(&artifact, b64_decode(MAC_ZIP_B64)).unwrap();

            let host = MockHost::new(Platform::Mac, target_app.clone(), true);
            let req = ApplyUpdateRequest {
                staged_artifact_path: artifact.to_string_lossy().into_owned(),
                ..base_req.clone()
            };
            assert_eq!(apply_update(&req, &host).unwrap(), ApplyOutcome::Updated);
            assert!(host.shutdown_called.load(Ordering::SeqCst));
            assert!(host.released_instance.load(Ordering::SeqCst));
            assert!(target_app.join("Contents/Info.plist").is_file());
            let py3 = target_app.join("Contents/Resources/python/bin/python3");
            assert!(fs::symlink_metadata(&py3).unwrap().file_type().is_symlink());
            assert_eq!(fs::read_link(&py3).unwrap(), PathBuf::from("python3.12"));
        }

        let win_exe = dir.path().join("dwss-official-account.exe");
        fs::write(&win_exe, b"old-exe").unwrap();
        let win_art = dir.path().join("new.exe");
        fs::write(&win_art, b64_decode(WIN_EXE_B64)).unwrap();
        let win_host = MockHost::new(Platform::Windows, win_exe.clone(), true);
        let win_req = ApplyUpdateRequest {
            staged_artifact_path: win_art.to_string_lossy().into_owned(),
            ..base_req
        };
        assert_eq!(apply_update(&win_req, &win_host).unwrap(), ApplyOutcome::Updated);
        assert_eq!(fs::read(&win_exe).unwrap().len(), 1904);
    }

    #[test]
    fn path_2_bad_signature_falls_back_without_touching_target() {
        let dir = tempfile::tempdir().unwrap();
        let target = dir.path().join("ReportToWeChat.app");
        fs::create_dir_all(&target).unwrap();
        fs::write(target.join("marker"), b"original").unwrap();
        let host = MockHost::new(Platform::Mac, target.clone(), true);
        let req = ApplyUpdateRequest {
            staged_artifact_path: dir.path().join("missing.zip").to_string_lossy().into_owned(),
            manifest_json: TEST_MANIFEST.replace("v4.1.0", "v4.9.9"),
            signature_text: TEST_SIG.into(),
            expected_tag: "v4.9.9".into(),
        };
        let outcome = apply_update(&req, &host).unwrap();
        assert!(matches!(outcome, ApplyOutcome::FallbackToReleasePage(_)));
        assert!(!host.shutdown_called.load(Ordering::SeqCst));
        assert_eq!(fs::read(target.join("marker")).unwrap(), b"original");
    }

    #[test]
    fn path_3_handoff_timeout_rolls_back_and_rejects_unowned_old_or_arbitrary_handoff() {
        let dir = tempfile::tempdir().unwrap();
        let target = dir.path().join("dwss-official-account.exe");
        fs::write(&target, b"original-binary").unwrap();
        let art = dir.path().join("new.exe");
        fs::write(&art, b64_decode(WIN_EXE_B64)).unwrap();

        let host = MockHost::new(Platform::Windows, target.clone(), false);
        let req = ApplyUpdateRequest {
            staged_artifact_path: art.to_string_lossy().into_owned(),
            manifest_json: TEST_MANIFEST.into(),
            signature_text: TEST_SIG.into(),
            expected_tag: "v4.1.0".into(),
        };
        let err = apply_update(&req, &host).unwrap_err();
        assert!(err.contains("已自动回滚旧版"));
        assert!(host.killed.load(Ordering::SeqCst));
        assert!(host.rolled_back.load(Ordering::SeqCst));
        assert_eq!(fs::read(&target).unwrap(), b"original-binary");

        // Pre-existing unowned .old must never be deleted.
        let unowned_old = sibling_with_suffix(&target, ".old");
        fs::write(&unowned_old, b"user-important-data").unwrap();
        let err_old = apply_update(&req, &host).unwrap_err();
        assert!(err_old.contains(".old"));
        assert_eq!(fs::read(&unowned_old).unwrap(), b"user-important-data");

        // Arbitrary --update-handoff old_path must be rejected without deletion.
        let unrelated = dir.path().join("precious.txt");
        fs::write(&unrelated, b"keep").unwrap();
        let fake_handoff = HandoffArgs {
            ready_signal: dir.path().join(".r2wx-handoff-fake.ready"),
            old_path: unrelated.clone(),
        };
        assert!(publish_handoff_ready(&fake_handoff, &target).is_err());
        assert_eq!(fs::read(&unrelated).unwrap(), b"keep");

        // Rollback restart error must be surfaced honestly, never reported as recovered.
        fs::remove_file(&unowned_old).unwrap();
        let mut fail_restart = MockHost::new(Platform::Windows, target.clone(), false);
        fail_restart.rollback_fail = true;
        assert!(apply_update(&req, &fail_restart).unwrap_err().contains("重启失败"));
        assert_eq!(fs::read(&target).unwrap(), b"original-binary");

        // Failed kill on timeout must abort before rollback swap.
        let mut fail_kill = MockHost::new(Platform::Windows, target.clone(), false);
        fail_kill.kill_fail = true;
        assert!(apply_update(&req, &fail_kill).unwrap_err().contains("已停止回滚"));
        assert!(!fail_kill.rolled_back.load(Ordering::SeqCst));
    }
}
