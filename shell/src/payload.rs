//! Windows 免安装单 EXE 载荷准备：三层快速启动缓存、原子解压到 `%LOCALAPPDATA%\报告转公众号\runtime\<ver>` 与旧版本清理。

use std::{
    collections::{BTreeMap, HashSet},
    fs::{self, File},
    io::{self, Read, Seek, Write},
    path::{Path, PathBuf},
    time::UNIX_EPOCH,
};

use serde::{Deserialize, Serialize};

pub use crate::payload_io::{
    archive_check_progress, check_manifest, check_tree, extraction_progress, hex, is_link, parse_footer,
    progress_fraction, read_footer, require_short_paths, sha256_file, sha256_reader_with, target_path, text,
    utf16_units, valid_runtime_version, BundleFile, CheckedManifest, Footer, Progress, ProgressThrottle, Slice,
    CRITICAL_FILES, MANIFEST_PATH, MAXIMUM_RUNTIME_PATH, READY_PATH,
};
use crate::payload_io::{invalid, linked_on_path};

pub trait Host {
    fn lock_preparation(&self) -> io::Result<Box<dyn std::any::Any>>;
    fn idle(&self, directory: &Path) -> bool;
}

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
struct ReadyFile {
    bytes: i64,
    modified: i64,
}

#[derive(Debug, Serialize, Deserialize)]
struct StartupDescription {
    version: String,
    archive_sha256: String,
    manifest_sha256: String,
}

fn ticks(path: &Path) -> io::Result<i64> {
    let modified = fs::metadata(path)?.modified()?;
    let since = modified.duration_since(UNIX_EPOCH).map_err(io::Error::other)?;
    Ok(621_355_968_000_000_000 + (since.as_nanos() / 100) as i64)
}

fn verify_file(root: &Path, name: &str, spec: &BundleFile) -> io::Result<()> {
    let path = target_path(root, name)?;
    let ok = fs::metadata(&path)
        .map(|m| m.is_file() && m.len() as i64 == spec.bytes)
        .unwrap_or(false)
        && sha256_file(&path)? == spec.sha256;
    if ok {
        Ok(())
    } else {
        Err(invalid(&format!("应用文件校验失败：{name}")))
    }
}

fn replace_file(path: &Path, data: &[u8]) -> io::Result<()> {
    let temporary = PathBuf::from(format!("{}.tmp", path.display()));
    {
        let mut file = File::create(&temporary)?;
        file.write_all(data)?;
        file.sync_all()?;
    }
    fs::rename(&temporary, path)
}

fn write_ready(root: &Path, manifest: &CheckedManifest, manifest_hash: &str) -> io::Result<()> {
    let mut out = format!("{}\n{manifest_hash}\n", manifest.version);
    let mut files = BTreeMap::new();
    for name in manifest.files.keys().map(String::as_str).chain([MANIFEST_PATH]) {
        let path = target_path(root, name)?;
        let meta = fs::metadata(&path)?;
        files.insert(name.to_string(), ReadyFile { bytes: meta.len() as i64, modified: ticks(&path)? });
    }
    out.push_str(&serde_json::to_string(&files).map_err(io::Error::other)?);
    out.push('\n');
    replace_file(&root.join(READY_PATH), out.as_bytes())
}

fn startup_path(runtime: &Path, manifest_hash: &str) -> PathBuf {
    runtime.join(format!(".startup-{manifest_hash}.json"))
}

fn write_startup(runtime: &Path, version: &str, archive_hash: &str, manifest_hash: &str) -> io::Result<()> {
    let desc = StartupDescription {
        version: version.into(),
        archive_sha256: archive_hash.into(),
        manifest_sha256: manifest_hash.into(),
    };
    let mut raw = serde_json::to_vec(&desc).map_err(io::Error::other)?;
    raw.push(b'\n');
    replace_file(&startup_path(runtime, manifest_hash), &raw)
}

pub fn try_startup(runtime: &Path, archive_hash: &str, manifest_hash: &str) -> Option<PathBuf> {
    let path = startup_path(runtime, manifest_hash);
    let meta = fs::symlink_metadata(&path).ok()?;
    if meta.len() > 4096 || is_link(&path) || is_link(runtime) {
        return None;
    }
    let desc: StartupDescription = serde_json::from_slice(&fs::read(&path).ok()?).ok()?;
    if desc.archive_sha256 != archive_hash
        || desc.manifest_sha256 != manifest_hash
        || !valid_runtime_version(&desc.version)
    {
        return None;
    }
    let destination = runtime.join(&desc.version);
    if is_link(&destination) || runtime.parent().is_some_and(is_link) {
        return None;
    }
    for name in CRITICAL_FILES.iter().chain([&READY_PATH]) {
        if linked_on_path(&destination, name) || !target_path(&destination, name).ok()?.is_file() {
            return None;
        }
    }
    let ready = fs::read_to_string(destination.join(READY_PATH)).ok()?;
    let mut lines = ready.lines();
    (lines.next() == Some(desc.version.as_str()) && lines.next() == Some(manifest_hash)).then_some(destination)
}

fn metadata_matches(root: &Path, manifest: &CheckedManifest, recorded: &BTreeMap<String, ReadyFile>) -> io::Result<bool> {
    if recorded.len() != manifest.files.len() + 1 {
        return Ok(false);
    }
    for name in manifest.files.keys().map(String::as_str).chain([MANIFEST_PATH]) {
        let Some(entry) = recorded.get(name) else {
            return Ok(false);
        };
        let path = target_path(root, name)?;
        if is_link(&path) {
            return Err(io::Error::other("应用运行目录不能包含链接。"));
        }
        let Ok(meta) = fs::metadata(&path) else {
            return Ok(false);
        };
        let spec_ok = manifest.files.get(name).is_none_or(|s| s.bytes == meta.len() as i64);
        if meta.len() as i64 != entry.bytes || ticks(&path)? != entry.modified || !spec_ok {
            return Ok(false);
        }
    }
    Ok(true)
}

pub fn cached_runtime(
    root: &Path,
    manifest: &CheckedManifest,
    manifest_hash: &str,
    verify: bool,
    progress: Progress,
) -> io::Result<bool> {
    if !root.is_dir() {
        return Ok(false);
    }
    if is_link(root) {
        return Err(io::Error::other("应用运行目录不能使用链接。"));
    }
    let Ok(marker) = fs::read_to_string(root.join(READY_PATH)) else {
        return Ok(false);
    };
    let lines: Vec<&str> = marker.lines().collect();
    if lines.len() < 2 || lines[0] != manifest.version || lines[1] != manifest_hash {
        return Ok(false);
    }
    if !verify && lines.len() == 3 {
        if let Ok(recorded) = serde_json::from_str::<BTreeMap<String, ReadyFile>>(lines[2]) {
            if metadata_matches(root, manifest, &recorded)? {
                return Ok(true);
            }
        }
    }
    verify_full_runtime(root, manifest, manifest_hash, progress)
}

fn verify_full_runtime(
    root: &Path,
    manifest: &CheckedManifest,
    manifest_hash: &str,
    progress: Progress,
) -> io::Result<bool> {
    if target_path(root, MANIFEST_PATH).and_then(|p| sha256_file(&p)).ok().as_deref() != Some(manifest_hash) {
        return Ok(false);
    }
    check_tree(root)?;
    let total = manifest.files.len() as u64;
    for (index, (name, spec)) in manifest.files.iter().enumerate() {
        if verify_file(root, name, spec).is_err() {
            return Ok(false);
        }
        progress(text::VERIFYING, index as u64 + 1, total);
    }
    let _ = write_ready(root, manifest, manifest_hash);
    Ok(true)
}

pub fn extract<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
    root: &Path,
    manifest: &CheckedManifest,
    progress: Progress,
) -> io::Result<()> {
    let mut seen = HashSet::new();
    let total: u64 = (0..archive.len())
        .filter_map(|i| archive.by_index_raw(i).ok().map(|e| e.size()))
        .sum();
    let mut completed = 0u64;
    let mut buffer = vec![0u8; 128 * 1024];
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(io::Error::other)?;
        let name = entry.name().to_string();
        if !seen.insert(name.clone()) || (name != MANIFEST_PATH && !manifest.files.contains_key(&name)) {
            return Err(invalid("应用压缩载荷与清单不一致。"));
        }
        extract_entry(&mut entry, root, &name, &mut buffer, &mut completed, total, progress)?;
        if let Some(spec) = manifest.files.get(&name) {
            verify_file(root, &name, spec)?;
        }
    }
    if seen.len() != manifest.files.len() + 1 {
        return Err(invalid("应用压缩载荷缺少文件。"));
    }
    check_tree(root)
}

fn extract_entry<R: Read>(
    entry: &mut R,
    root: &Path,
    name: &str,
    buffer: &mut [u8],
    completed: &mut u64,
    total: u64,
    progress: Progress,
) -> io::Result<()> {
    let destination = target_path(root, name)?;
    if let Some(parent) = destination.parent() {
        fs::create_dir_all(parent)?;
    }
    let mut target = fs::OpenOptions::new().write(true).create_new(true).open(&destination)?;
    loop {
        let count = entry.read(buffer)?;
        if count == 0 {
            break;
        }
        target.write_all(&buffer[..count])?;
        *completed += count as u64;
        let (done, all) = extraction_progress(*completed, total);
        progress(text::EXTRACTING, done, all);
    }
    target.sync_all()
}

pub fn delete_runtime(path: &Path) -> io::Result<()> {
    if !path.exists() {
        return Ok(());
    }
    check_tree(path)?;
    fs::remove_dir_all(path)
}

pub fn prepare_runtime(
    exe: &Path,
    footer: &Footer,
    runtime: &Path,
    repair: bool,
    host: &dyn Host,
    progress: Progress,
) -> io::Result<PathBuf> {
    let mut archive = zip::ZipArchive::new(Slice::new(File::open(exe)?, footer.offset, footer.length))
        .map_err(io::Error::other)?;
    let manifest = read_archive_manifest(&mut archive, &footer.manifest_sha256)?;
    let destination = runtime.join(&manifest.version);
    progress(text::WAITING, 0, 1);
    let _gate = host.lock_preparation()?;
    fs::create_dir_all(runtime)?;
    if runtime.parent().is_some_and(is_link) || is_link(runtime) {
        return Err(io::Error::other("应用运行目录不能使用链接。"));
    }
    if !cached_runtime(&destination, &manifest, &footer.manifest_sha256, repair, progress)? {
        extract_fresh(exe, footer, runtime, &destination, &mut archive, &manifest, host, progress)?;
    }
    let _ = write_startup(runtime, &manifest.version, &footer.archive_sha256, &footer.manifest_sha256);
    Ok(destination)
}

fn read_archive_manifest<R: Read + Seek>(
    archive: &mut zip::ZipArchive<R>,
    expected_sha256: &str,
) -> io::Result<CheckedManifest> {
    let mut entry = archive
        .by_name(MANIFEST_PATH)
        .map_err(|_| invalid("应用文件清单缺失或无效，请重新获取应用。"))?;
    if entry.size() > 64 * 1024 * 1024 {
        return Err(invalid("应用文件清单体积异常。"));
    }
    let mut raw = Vec::new();
    entry.read_to_end(&mut raw)?;
    check_manifest(&raw, expected_sha256)
}

#[allow(clippy::too_many_arguments)]
fn extract_fresh<R: Read + Seek>(
    exe: &Path,
    footer: &Footer,
    runtime: &Path,
    destination: &Path,
    archive: &mut zip::ZipArchive<R>,
    manifest: &CheckedManifest,
    host: &dyn Host,
    progress: Progress,
) -> io::Result<()> {
    if destination.exists() && !host.idle(destination) {
        return Err(io::Error::other("此版本正在运行，请退出后重试。"));
    }
    verify_archive_sha(exe, footer, progress)?;
    let temporary = runtime.join(format!(".extract-{}", manifest.version));
    require_short_paths(&temporary, manifest.files.keys())?;
    delete_runtime(&temporary)?;
    fs::create_dir_all(&temporary)?;
    let outcome = (|| {
        extract(archive, &temporary, manifest, progress)?;
        if sha256_file(&target_path(&temporary, MANIFEST_PATH)?)? != footer.manifest_sha256 {
            return Err(invalid("应用文件清单校验失败。"));
        }
        write_ready(&temporary, manifest, &footer.manifest_sha256)?;
        delete_runtime(destination)?;
        fs::rename(&temporary, destination)
    })();
    if outcome.is_err() {
        let _ = delete_runtime(&temporary);
    }
    outcome
}

fn verify_archive_sha(exe: &Path, footer: &Footer, progress: Progress) -> io::Result<()> {
    let (done, all) = archive_check_progress(0, footer.length);
    progress(text::CHECKING_ARCHIVE, done.max(1), all);
    let digest = sha256_reader_with(Slice::new(File::open(exe)?, footer.offset, footer.length), &mut |read| {
        let (d, a) = archive_check_progress(read, footer.length);
        progress(text::CHECKING_ARCHIVE, d.max(1), a);
    })?;
    if digest != footer.archive_sha256 {
        return Err(invalid("应用压缩载荷校验失败，请重新获取应用。"));
    }
    Ok(())
}

pub fn obtain_runtime(
    exe: &Path,
    footer: &Footer,
    runtime: &Path,
    repair: bool,
    host: &dyn Host,
    progress: Progress,
    schedule_cleanup: &dyn Fn(PathBuf),
) -> io::Result<PathBuf> {
    let cached = if repair {
        let _ = fs::remove_file(startup_path(runtime, &footer.manifest_sha256));
        None
    } else {
        try_startup(runtime, &footer.archive_sha256, &footer.manifest_sha256)
    };
    let destination = match cached {
        Some(dir) => dir,
        None => prepare_runtime(exe, footer, runtime, repair, host, progress)?,
    };
    schedule_cleanup(destination.clone());
    Ok(destination)
}

pub fn cleanup(runtime: &Path, current: &Path, host: &dyn Host) {
    let Ok(entries) = fs::read_dir(runtime) else { return };
    for entry in entries.flatten() {
        let directory = entry.path();
        let name = entry.file_name().to_string_lossy().into_owned();
        if directory == current || !valid_runtime_version(&name) || !directory.is_dir() {
            continue;
        }
        let Ok(marker) = fs::read_to_string(directory.join(READY_PATH)) else { continue };
        let lines: Vec<&str> = marker.lines().collect();
        let hash_ok = lines
            .get(1)
            .is_some_and(|h| h.len() == 64 && h.bytes().all(|b| b.is_ascii_hexdigit()));
        if (lines.len() == 2 || lines.len() == 3) && lines[0] == name && hash_ok && host.idle(&directory) {
            let _ = delete_runtime(&directory);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::identity::PAYLOAD_MAGIC;
    use sha2::{Digest, Sha256};
    use std::io::Cursor;

    struct DummyHost;
    impl Host for DummyHost {
        fn lock_preparation(&self) -> io::Result<Box<dyn std::any::Any>> {
            Ok(Box::new(()))
        }
        fn idle(&self, _: &Path) -> bool {
            true
        }
    }

    fn build_test_exe(dir: &Path, version: &str) -> (PathBuf, Footer) {
        let files = [
            ("python/python.exe", b"py".as_slice()),
            ("python/pythonw.exe", b"pyw".as_slice()),
            ("python/python312.dll", b"dll".as_slice()),
            ("python/python312.zip", b"zip".as_slice()),
            ("resources/app/app.py", b"print('ok')".as_slice()),
            ("resources/app/report_to_wechat/app/cli.py", b"def main(): pass".as_slice()),
        ];
        let mut manifest_files = BTreeMap::new();
        for (name, bytes) in files {
            manifest_files.insert(
                name.to_string(),
                BundleFile { bytes: bytes.len() as i64, sha256: hex(&Sha256::digest(bytes)) },
            );
        }
        let manifest_raw = serde_json::to_vec(&serde_json::json!({
            "name": "ReportToWeChat",
            "version": version,
            "platform": "windows-x64",
            "files": manifest_files,
        }))
        .unwrap();
        let mut zip_buf = Cursor::new(Vec::new());
        {
            let mut writer = zip::ZipWriter::new(&mut zip_buf);
            let opts = zip::write::SimpleFileOptions::default();
            for (name, bytes) in files {
                writer.start_file(name, opts).unwrap();
                writer.write_all(bytes).unwrap();
            }
            writer.start_file(MANIFEST_PATH, opts).unwrap();
            writer.write_all(&manifest_raw).unwrap();
            writer.finish().unwrap();
        }
        let zip_bytes = zip_buf.into_inner();
        let prefix = b"MZstub";
        let mut raw = Vec::new();
        raw.extend_from_slice(prefix);
        raw.extend_from_slice(&zip_bytes);
        let archive_sha = Sha256::digest(&zip_bytes);
        let manifest_sha = Sha256::digest(&manifest_raw);
        raw.extend_from_slice(PAYLOAD_MAGIC);
        raw.extend_from_slice(&(prefix.len() as u64).to_le_bytes());
        raw.extend_from_slice(&(zip_bytes.len() as u64).to_le_bytes());
        raw.extend_from_slice(&archive_sha);
        raw.extend_from_slice(&manifest_sha);
        let exe = dir.join("app.exe");
        fs::write(&exe, &raw).unwrap();
        let footer = read_footer(&mut File::open(&exe).unwrap()).unwrap();
        (exe, footer)
    }

    #[test]
    fn extracts_caches_and_cleans_old_runtime() {
        let dir = tempfile::tempdir().unwrap();
        let runtime = dir.path().join("runtime");
        let (exe, footer) = build_test_exe(dir.path(), "4.0.0-beta1");
        let cleaned = std::cell::RefCell::new(Vec::new());
        let dest = obtain_runtime(
            &exe,
            &footer,
            &runtime,
            false,
            &DummyHost,
            &|_, _, _| {},
            &|p| cleaned.borrow_mut().push(p),
        )
        .unwrap();
        assert!(dest.join("resources/app/app.py").is_file());
        assert_eq!(cleaned.borrow().len(), 1);
        assert_eq!(try_startup(&runtime, &footer.archive_sha256, &footer.manifest_sha256), Some(dest.clone()));

        fs::remove_file(dest.join("python/python312.dll")).unwrap();
        assert_eq!(try_startup(&runtime, &footer.archive_sha256, &footer.manifest_sha256), None);
        fs::write(dest.join("python/python312.dll"), b"dll").unwrap();
        assert_eq!(try_startup(&runtime, &footer.archive_sha256, &footer.manifest_sha256), Some(dest.clone()));

        let (exe2, footer2) = build_test_exe(dir.path(), "4.0.1");
        let dest2 = obtain_runtime(&exe2, &footer2, &runtime, false, &DummyHost, &|_, _, _| {}, &|_| {}).unwrap();
        cleanup(&runtime, &dest2, &DummyHost);
        assert!(!dest.exists());
        assert!(dest2.is_dir());
    }

    #[test]
    fn enforces_utf16_path_limit() {
        let long_name = "a".repeat(250);
        assert!(require_short_paths(Path::new("/tmp"), std::iter::once(&long_name)).is_err());
        let short_name = "中文/文件.py".to_string();
        assert_eq!(utf16_units(Path::new("中文")), 2);
        assert!(require_short_paths(Path::new("/tmp"), std::iter::once(&short_name)).is_ok());
    }
}
