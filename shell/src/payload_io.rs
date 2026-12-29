//! Windows 单 EXE 载荷 I/O 辅助：88 字节 `R2WX0001` 尾部解析、ZIP 切片读取、清单校验、UTF-16 路径长度与符号链接检查。

use std::{
    collections::{BTreeMap, HashSet},
    fs::{self, File},
    io::{self, Read, Seek, SeekFrom},
    path::{Path, PathBuf},
    time::{Duration, Instant},
};

use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};

use crate::identity::{PAYLOAD_FOOTER_SIZE, PAYLOAD_MAGIC};

pub const MANIFEST_PATH: &str = "resources/bundle-manifest.json";
pub const READY_PATH: &str = ".r2wx-ready";
pub const MAXIMUM_RUNTIME_PATH: usize = 240;
pub const ARCHIVE_CHECK_SHARE: u64 = 10;

pub const CRITICAL_FILES: &[&str] = &[
    "python/python.exe",
    "python/pythonw.exe",
    "python/python312.dll",
    "python/python312.zip",
    "resources/app/app.py",
    "resources/app/report_to_wechat/app/cli.py",
];

pub type Progress<'a> = &'a dyn Fn(&str, u64, u64);

pub mod text {
    pub const WAITING: &str = "正在等待应用准备完成…";
    pub const CHECKING_ARCHIVE: &str = "首次启动，正在校验应用安装包…";
    pub const EXTRACTING: &str = "首次启动，正在准备应用…";
    pub const VERIFYING: &str = "正在校验应用…";
}

pub fn invalid(message: &str) -> io::Error {
    io::Error::new(io::ErrorKind::InvalidData, message.to_string())
}

pub fn hex(bytes: &[u8]) -> String {
    bytes.iter().map(|b| format!("{b:02x}")).collect()
}

pub fn sha256_reader_with(mut reader: impl Read, on_read: &mut dyn FnMut(u64)) -> io::Result<String> {
    let mut hash = Sha256::new();
    let mut buffer = vec![0u8; 512 * 1024];
    let mut total = 0u64;
    loop {
        let count = reader.read(&mut buffer)?;
        if count == 0 {
            return Ok(hex(&hash.finalize()));
        }
        hash.update(&buffer[..count]);
        total += count as u64;
        on_read(total);
    }
}

pub fn sha256_file(path: &Path) -> io::Result<String> {
    sha256_reader_with(File::open(path)?, &mut |_| {})
}

pub fn archive_check_progress(read: u64, total: u64) -> (u64, u64) {
    (read.min(total) * ARCHIVE_CHECK_SHARE, total.max(1) * 100)
}

pub fn extraction_progress(written: u64, total: u64) -> (u64, u64) {
    let total = total.max(1);
    (total * ARCHIVE_CHECK_SHARE + written.min(total) * (100 - ARCHIVE_CHECK_SHARE), total * 100)
}

pub fn progress_fraction(done: u64, total: u64) -> Option<f64> {
    (done > 0 && total > 0).then(|| (done as f64 / total as f64).min(1.0))
}

#[derive(Default)]
pub struct ProgressThrottle {
    last: Option<(Instant, String, Option<u32>)>,
}

impl ProgressThrottle {
    pub const INTERVAL: Duration = Duration::from_millis(60);

    pub fn admit(&mut self, now: Instant, label: &str, done: u64, total: u64) -> bool {
        let shown = progress_fraction(done, total).map(|f| (f * 1000.0) as u32);
        let finished = total > 0 && done >= total;
        let allow = match &self.last {
            None => true,
            Some((at, prev_label, prev_shown)) => {
                prev_label != label
                    || prev_shown.is_some() != shown.is_some()
                    || (finished && *prev_shown != shown)
                    || (*prev_shown != shown && now.duration_since(*at) >= Self::INTERVAL)
            }
        };
        if allow {
            self.last = Some((now, label.to_string(), shown));
        }
        allow
    }
}

pub fn valid_runtime_version(version: &str) -> bool {
    let digits = |s: &str| !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit());
    let cleaned = version.strip_prefix('v').unwrap_or(version);
    let (core, beta) = if let Some((c, b)) = cleaned.split_once("-beta") {
        (c, Some(b))
    } else if let Some((c, b)) = cleaned.split_once(" beta ") {
        (c, Some(b))
    } else {
        (cleaned, None)
    };
    let parts: Vec<&str> = core.split('.').collect();
    match beta {
        Some(b) => parts.len() == 3 && parts.iter().all(|p| digits(p)) && digits(b),
        None => (parts.len() == 3 || parts.len() == 4) && parts.iter().all(|p| digits(p)),
    }
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Footer {
    pub offset: u64,
    pub length: u64,
    pub archive_sha256: String,
    pub manifest_sha256: String,
}

pub fn read_footer(file: &mut File) -> io::Result<Footer> {
    let size = file.metadata()?.len();
    if size < PAYLOAD_FOOTER_SIZE as u64 {
        return Err(invalid("应用载荷缺失，请重新获取应用。"));
    }
    file.seek(SeekFrom::Start(size - PAYLOAD_FOOTER_SIZE as u64))?;
    let mut raw = [0u8; PAYLOAD_FOOTER_SIZE];
    file.read_exact(&mut raw)?;
    parse_footer(&raw, size)
}

pub fn parse_footer(raw: &[u8; PAYLOAD_FOOTER_SIZE], file_size: u64) -> io::Result<Footer> {
    let offset = u64::from_le_bytes(raw[8..16].try_into().unwrap());
    let length = u64::from_le_bytes(raw[16..24].try_into().unwrap());
    let footer = PAYLOAD_FOOTER_SIZE as u64;
    if &raw[..8] != PAYLOAD_MAGIC
        || offset < 2
        || offset > file_size - footer
        || length != file_size - footer - offset
    {
        return Err(invalid("应用载荷长度或魔数错误，请重新获取应用。"));
    }
    Ok(Footer {
        offset,
        length,
        archive_sha256: hex(&raw[24..56]),
        manifest_sha256: hex(&raw[56..88]),
    })
}

pub struct Slice {
    file: File,
    start: u64,
    length: u64,
    position: u64,
}

impl Slice {
    pub fn new(file: File, start: u64, length: u64) -> Self {
        Self { file, start, length, position: 0 }
    }
}

impl Read for Slice {
    fn read(&mut self, buffer: &mut [u8]) -> io::Result<usize> {
        let left = self.length - self.position;
        if left == 0 {
            return Ok(0);
        }
        let wanted = (buffer.len() as u64).min(left) as usize;
        self.file.seek(SeekFrom::Start(self.start + self.position))?;
        let count = self.file.read(&mut buffer[..wanted])?;
        self.position += count as u64;
        Ok(count)
    }
}

impl Seek for Slice {
    fn seek(&mut self, position: SeekFrom) -> io::Result<u64> {
        let next = match position {
            SeekFrom::Start(v) => v as i128,
            SeekFrom::Current(d) => self.position as i128 + d as i128,
            SeekFrom::End(d) => self.length as i128 + d as i128,
        };
        if next < 0 || next > self.length as i128 {
            return Err(invalid("载荷读取范围错误。"));
        }
        self.position = next as u64;
        Ok(self.position)
    }
}

#[derive(Debug, Clone, Deserialize, Serialize, PartialEq, Eq)]
pub struct BundleFile {
    pub bytes: i64,
    pub sha256: String,
}

#[derive(Debug, Clone, Deserialize)]
pub struct Manifest {
    pub name: Option<String>,
    pub version: Option<String>,
    pub platform: Option<String>,
    pub files: Option<BTreeMap<String, BundleFile>>,
}

pub struct CheckedManifest {
    pub version: String,
    pub files: BTreeMap<String, BundleFile>,
}

const INVALID_NAME_CHARS: &[char] = &['<', '>', ':', '"', '/', '\\', '|', '?', '*'];

pub fn target_path(root: &Path, name: &str) -> io::Result<PathBuf> {
    if name.is_empty() || name.contains('\\') || name.contains(':') {
        return Err(invalid("应用载荷包含无效文件名。"));
    }
    let mut target = root.to_path_buf();
    for part in name.split('/') {
        if part.is_empty()
            || part == "."
            || part == ".."
            || part.ends_with('.')
            || part.ends_with(' ')
            || part.chars().any(|c| (c as u32) < 32 || INVALID_NAME_CHARS.contains(&c))
        {
            return Err(invalid("应用载荷包含无效文件名。"));
        }
        target.push(part);
    }
    Ok(target)
}

pub fn check_manifest(raw: &[u8], expected_sha256: &str) -> io::Result<CheckedManifest> {
    if hex(&Sha256::digest(raw)) != expected_sha256 {
        return Err(invalid("应用文件清单校验失败，请重新获取应用。"));
    }
    let manifest: Manifest = serde_json::from_slice(raw).map_err(|_| invalid("应用文件清单格式错误。"))?;
    let version = manifest.version.unwrap_or_default();
    let files = manifest.files.unwrap_or_default();
    if manifest.name.as_deref() != Some("ReportToWeChat")
        || manifest.platform.as_deref() != Some("windows-x64")
        || !valid_runtime_version(&version)
        || files.is_empty()
    {
        return Err(invalid("应用文件清单字段不匹配。"));
    }
    validate_manifest_entries(&files)?;
    Ok(CheckedManifest { version, files })
}

fn validate_manifest_entries(files: &BTreeMap<String, BundleFile>) -> io::Result<()> {
    let mut names = HashSet::new();
    for (name, spec) in files {
        target_path(Path::new("/"), name)?;
        let lower = name.to_lowercase();
        if !names.insert(lower.clone())
            || lower == READY_PATH
            || lower == MANIFEST_PATH
            || spec.bytes < 0
            || spec.sha256.len() != 64
            || !spec.sha256.bytes().all(|b| matches!(b, b'0'..=b'9' | b'a'..=b'f'))
        {
            return Err(invalid("应用文件清单条目错误。"));
        }
    }
    if CRITICAL_FILES.iter().any(|name| !files.contains_key(*name)) {
        return Err(invalid("应用关键入口缺失。"));
    }
    Ok(())
}

pub fn utf16_units(path: &Path) -> usize {
    #[cfg(windows)]
    {
        use std::os::windows::ffi::OsStrExt;
        path.as_os_str().encode_wide().count()
    }
    #[cfg(not(windows))]
    {
        path.to_string_lossy().encode_utf16().count()
    }
}

pub fn require_short_paths<'a>(directory: &Path, files: impl Iterator<Item = &'a String>) -> io::Result<()> {
    let longest = files
        .map(|file| utf16_units(&target_path(directory, file).unwrap_or_else(|_| directory.join(file))))
        .max()
        .unwrap_or(0);
    if longest > MAXIMUM_RUNTIME_PATH {
        return Err(io::Error::other(format!(
            "应用数据目录路径过长（需要 {longest} 字符，上限 {MAXIMUM_RUNTIME_PATH}），请缩短 LOCALAPPDATA 后重试。"
        )));
    }
    Ok(())
}

pub fn is_link(path: &Path) -> bool {
    let Ok(meta) = fs::symlink_metadata(path) else {
        return false;
    };
    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        if meta.file_attributes() & 0x400 != 0 {
            return true;
        }
    }
    meta.file_type().is_symlink()
}

pub fn check_tree(directory: &Path) -> io::Result<()> {
    if is_link(directory) {
        return Err(io::Error::other("应用运行目录不能使用链接。"));
    }
    for entry in fs::read_dir(directory)? {
        let path = entry?.path();
        if is_link(&path) {
            return Err(io::Error::other("应用运行目录不能包含链接。"));
        }
        if path.is_dir() {
            check_tree(&path)?;
        }
    }
    Ok(())
}

pub fn linked_on_path(root: &Path, name: &str) -> bool {
    let mut path = root.to_path_buf();
    for part in name.split('/') {
        if part.is_empty() || part == "." || part == ".." {
            return true;
        }
        path.push(part);
        if is_link(&path) {
            return true;
        }
    }
    false
}
