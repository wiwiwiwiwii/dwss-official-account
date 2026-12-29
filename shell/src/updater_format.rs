//! 更新包二进制格式深度校验：macOS arm64 Mach-O / `Info.plist` / 内置 Python / 相对符号链接，
//! Windows AMD64 PE32+ / 嵌入式 `R2WX0001` 载荷与清单，以及旧版 `.old` 归属校验。

use std::{
    collections::{HashMap, HashSet},
    fs::{self, File},
    io::Read,
    path::Path,
};

use crate::{cli::Platform, identity, payload_io, updater_verify::parse_version};

const S_IFMT: u32 = 0o170_000;
const S_IFLNK: u32 = 0o120_000;
const CPU_TYPE_ARM64: u32 = 0x0100_000C;
const MH_MAGIC_64_LE: [u8; 4] = [0xCF, 0xFA, 0xED, 0xFE];
const FAT_MAGIC_BE: [u8; 4] = [0xCA, 0xFE, 0xBA, 0xBE];
const FAT_MAGIC_64_BE: [u8; 4] = [0xCA, 0xFE, 0xBA, 0xBF];
const MH_EXECUTE: u32 = 2;
const PE_MACHINE_AMD64: u16 = 0x8664;
const PE_OPT_MAGIC_PE32_PLUS: u16 = 0x020B;
const MAX_PLIST_BYTES: u64 = 1024 * 1024;
const MAX_MACHO_HEADER_READ: usize = 64 * 1024;
const MAX_SYMLINK_TARGET_BYTES: u64 = 4096;

pub fn is_zip_symlink(unix_mode: Option<u32>) -> bool {
    unix_mode.is_some_and(|m| (m & S_IFMT) == S_IFLNK)
}

/// 校验 ZIP 内相对符号链接目标不会逃逸出 `app_root`，并返回归一化后的包内逻辑路径。
pub fn resolve_relative_zip_link(entry_name: &str, link_target: &str, app_root: &str) -> Result<String, String> {
    let target = link_target.trim_end_matches('\0');
    if target.is_empty() || target.starts_with('/') || target.contains('\\') {
        return Err(format!("更新包包含非法符号链接目标：{entry_name} -> {target}"));
    }
    let mut stack: Vec<&str> = entry_name.split('/').collect();
    stack.pop();
    for part in target.split('/') {
        match part {
            "" | "." => {}
            ".." => {
                if stack.len() <= 1 {
                    return Err(format!("更新包符号链接越界：{entry_name} -> {target}"));
                }
                stack.pop();
            }
            seg => stack.push(seg),
        }
    }
    if stack.first().copied() != Some(app_root) {
        return Err(format!("更新包符号链接脱离 .app 根目录：{entry_name} -> {target}"));
    }
    Ok(stack.join("/"))
}

pub fn is_valid_arm64_macho(bytes: &[u8]) -> bool {
    if bytes.len() < 28 {
        return false;
    }
    let magic: [u8; 4] = bytes[0..4].try_into().unwrap();
    if magic == MH_MAGIC_64_LE {
        let cputype = u32::from_le_bytes(bytes[4..8].try_into().unwrap());
        let filetype = u32::from_le_bytes(bytes[12..16].try_into().unwrap());
        return cputype == CPU_TYPE_ARM64 && filetype == MH_EXECUTE;
    }
    if magic == FAT_MAGIC_BE || magic == FAT_MAGIC_64_BE {
        let nfat = u32::from_be_bytes(bytes[4..8].try_into().unwrap()) as usize;
        if nfat == 0 || nfat > 16 {
            return false;
        }
        let stride = if magic == FAT_MAGIC_64_BE { 32 } else { 20 };
        for idx in 0..nfat {
            let off = 8 + idx * stride;
            if off + stride > bytes.len() {
                return false;
            }
            let cputype = u32::from_be_bytes(bytes[off..off + 4].try_into().unwrap());
            if cputype == CPU_TYPE_ARM64 {
                return true;
            }
        }
    }
    false
}

pub fn parse_xml_plist_strings(xml: &str) -> Result<HashMap<String, String>, String> {
    if !xml.contains("<plist") || !xml.contains("<dict>") {
        return Err("Info.plist 不是有效的 XML plist。".into());
    }
    let mut map = HashMap::new();
    let mut rest = xml;
    while let Some(k_start) = rest.find("<key>") {
        let after_k = &rest[k_start + 5..];
        let Some(k_end) = after_k.find("</key>") else {
            return Err("Info.plist 存在未闭合的 <key> 标签。".into());
        };
        let key = after_k[..k_end].trim().to_string();
        rest = &after_k[k_end + 6..];
        let trimmed = rest.trim_start();
        if let Some(after_s) = trimmed.strip_prefix("<string>") {
            let Some(s_end) = after_s.find("</string>") else {
                return Err("Info.plist 存在未闭合的 <string> 标签。".into());
            };
            map.insert(key, after_s[..s_end].trim().to_string());
            rest = &after_s[s_end + 9..];
        }
    }
    Ok(map)
}

fn verify_info_plist(bytes: &[u8], expected_version: &str) -> Result<(), String> {
    let xml = std::str::from_utf8(bytes).map_err(|_| "Info.plist 不是有效 UTF-8。")?;
    let pairs = parse_xml_plist_strings(xml)?;
    if pairs.get("CFBundleIdentifier").map(String::as_str) != Some(identity::APP_ID) {
        return Err("Info.plist 的 CFBundleIdentifier 不匹配。".into());
    }
    if pairs.get("CFBundleExecutable").map(String::as_str) != Some(identity::APP_PRODUCT_NAME) {
        return Err("Info.plist 的 CFBundleExecutable 不匹配。".into());
    }
    let found_ver = pairs
        .get("R2WXVersion")
        .ok_or("Info.plist 缺少 R2WXVersion 字段。")?;
    let expected = parse_version(expected_version).ok_or("无法解析预期版本号。")?;
    let found = parse_version(found_ver).ok_or("无法解析 Info.plist 中的版本号。")?;
    if found != expected {
        return Err(format!("Info.plist 版本 {found_ver} 与清单版本 {expected_version} 不一致。"));
    }
    Ok(())
}

struct MacZipInventory {
    app_root: String,
    regular_files: HashSet<String>,
    symlinks: HashMap<String, String>,
    plist_bytes: Option<Vec<u8>>,
    exec_bytes: Option<Vec<u8>>,
}

fn scan_macos_zip(archive: &mut zip::ZipArchive<File>) -> Result<MacZipInventory, String> {
    let mut app_root: Option<String> = None;
    let mut regular_files = HashSet::new();
    let mut symlinks = HashMap::new();
    let mut plist_bytes = None;
    let mut exec_bytes = None;
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).map_err(|e| format!("读取 ZIP 条目失败：{e}"))?;
        let name = entry.name().to_string();
        if name.starts_with('/') || name.contains('\\') || name.split('/').any(|p| p == "..") {
            return Err("macOS 更新包包含非法路径。".into());
        }
        let top = name.split('/').next().unwrap_or_default().to_string();
        if !top.ends_with(".app") {
            return Err(format!("macOS 更新包顶层包含非 .app 条目：{top}"));
        }
        if let Some(prev) = &app_root {
            if prev != &top {
                return Err("macOS 更新包包含多个 .app 目录。".into());
            }
        } else {
            app_root = Some(top.clone());
        }
        if entry.is_dir() {
            continue;
        }
        if is_zip_symlink(entry.unix_mode()) {
            let resolved = read_and_validate_symlink(&mut entry, &name, &top)?;
            symlinks.insert(name, resolved);
            continue;
        }
        regular_files.insert(name.clone());
        if name == format!("{top}/Contents/Info.plist") {
            plist_bytes = Some(read_bounded(&mut entry, MAX_PLIST_BYTES, "Info.plist")?);
        } else if name == format!("{top}/Contents/MacOS/{}", identity::APP_PRODUCT_NAME) {
            exec_bytes = Some(read_head(&mut entry, MAX_MACHO_HEADER_READ)?);
        }
    }
    let root = app_root.ok_or("macOS 更新包缺少 .app 目录。")?;
    Ok(MacZipInventory { app_root: root, regular_files, symlinks, plist_bytes, exec_bytes })
}

fn read_and_validate_symlink<R: Read>(
    entry: &mut zip::read::ZipFile<'_, R>,
    name: &str,
    app_root: &str,
) -> Result<String, String> {
    let raw = read_bounded(entry, MAX_SYMLINK_TARGET_BYTES, "符号链接")?;
    let target = std::str::from_utf8(&raw).map_err(|_| "更新包符号链接目标不是有效 UTF-8。")?;
    resolve_relative_zip_link(name, target, app_root)
}

fn read_bounded(reader: &mut impl Read, max_bytes: u64, label: &str) -> Result<Vec<u8>, String> {
    let mut buf = Vec::new();
    reader
        .take(max_bytes + 1)
        .read_to_end(&mut buf)
        .map_err(|e| format!("读取 {label} 失败：{e}"))?;
    if buf.len() as u64 > max_bytes {
        return Err(format!("{label} 体积超出限制。"));
    }
    Ok(buf)
}

fn read_head(reader: &mut impl Read, max_bytes: usize) -> Result<Vec<u8>, String> {
    let mut buf = Vec::new();
    reader
        .take(max_bytes as u64)
        .read_to_end(&mut buf)
        .map_err(|e| format!("读取可执行文件头失败：{e}"))?;
    Ok(buf)
}

fn resolve_zip_entry(inv: &MacZipInventory, start: &str) -> Result<String, String> {
    let mut current = start.to_string();
    for _ in 0..8 {
        if inv.regular_files.contains(&current) {
            return Ok(current);
        }
        let Some(next) = inv.symlinks.get(&current) else {
            return Err(format!("macOS 更新包缺少关键文件：{start}"));
        };
        current = next.clone();
    }
    Err(format!("macOS 更新包符号链接层级过深：{start}"))
}

pub fn verify_macos_zip(artifact: &Path, expected_version: &str) -> Result<(), String> {
    let file = File::open(artifact).map_err(|e| format!("无法打开 macOS 更新包：{e}"))?;
    let mut archive = zip::ZipArchive::new(file).map_err(|e| format!("macOS 更新包不是有效 ZIP：{e}"))?;
    let inv = scan_macos_zip(&mut archive)?;
    let plist = inv.plist_bytes.as_deref().ok_or("macOS 更新包缺少 Contents/Info.plist。")?;
    verify_info_plist(plist, expected_version)?;
    let exec = inv
        .exec_bytes
        .as_deref()
        .ok_or("macOS 更新包缺少主可执行文件 Contents/MacOS/ReportToWeChat。")?;
    if !is_valid_arm64_macho(exec) {
        return Err("macOS 更新包主程序不是有效的 arm64 Mach-O 可执行文件。".into());
    }
    let bundled = format!("{}/Contents/Resources/bundled.json", inv.app_root);
    let cli_entry = format!("{}/Contents/Resources/app/report_to_wechat/app/cli.py", inv.app_root);
    let app_entry = format!("{}/Contents/Resources/app/app.py", inv.app_root);
    if !inv.regular_files.contains(&bundled)
        || (!inv.regular_files.contains(&cli_entry) && !inv.regular_files.contains(&app_entry))
    {
        return Err("macOS 更新包缺少内置应用载荷或 bundled.json。".into());
    }
    let py_entry = format!("{}/Contents/Resources/python/bin/python3", inv.app_root);
    let resolved_py = resolve_zip_entry(&inv, &py_entry)?;
    let mut py_file = archive
        .by_name(&resolved_py)
        .map_err(|e| format!("读取内置 Python 失败：{e}"))?;
    let py_head = read_head(&mut py_file, MAX_MACHO_HEADER_READ)?;
    if !is_valid_arm64_macho(&py_head) {
        return Err("macOS 更新包内置 Python 不是有效的 arm64 Mach-O 可执行文件。".into());
    }
    Ok(())
}

pub fn is_valid_amd64_pe(head: &[u8]) -> bool {
    if head.len() < 0x40 || &head[0..2] != b"MZ" {
        return false;
    }
    let pe_off = u32::from_le_bytes(head[0x3C..0x40].try_into().unwrap()) as usize;
    if pe_off < 0x40 || pe_off + 26 > head.len() {
        return false;
    }
    if &head[pe_off..pe_off + 4] != b"PE\0\0" {
        return false;
    }
    let machine = u16::from_le_bytes(head[pe_off + 4..pe_off + 6].try_into().unwrap());
    let opt_size = u16::from_le_bytes(head[pe_off + 20..pe_off + 22].try_into().unwrap());
    let opt_magic = u16::from_le_bytes(head[pe_off + 24..pe_off + 26].try_into().unwrap());
    machine == PE_MACHINE_AMD64 && opt_size >= 2 && opt_magic == PE_OPT_MAGIC_PE32_PLUS
}

pub fn find_version_marker(haystack: &[u8]) -> Option<String> {
    let prefix = identity::version_marker_prefix();
    let pos = haystack.windows(prefix.len()).position(|w| w == prefix)?;
    let rest = &haystack[pos + prefix.len()..];
    let end = rest.iter().position(|&b| b == 0)?;
    std::str::from_utf8(&rest[..end]).ok().map(String::from)
}

pub fn verify_windows_exe(artifact: &Path, expected_version: &str) -> Result<(), String> {
    let mut file = File::open(artifact).map_err(|e| format!("无法打开 Windows 更新包：{e}"))?;
    let footer = payload_io::read_footer(&mut file)
        .map_err(|e| format!("Windows 更新包缺少有效 R2WX0001 载荷尾：{e}"))?;
    let prefix_len = usize::try_from(footer.offset).map_err(|_| "PE 头部长度溢出。")?;
    let mut head = vec![0u8; prefix_len];
    use std::io::Seek;
    file.seek(std::io::SeekFrom::Start(0))
        .and_then(|_| file.read_exact(&mut head))
        .map_err(|e| format!("读取 PE 头部失败：{e}"))?;
    if !is_valid_amd64_pe(&head) {
        return Err("Windows 更新包不是有效的 AMD64 PE32+ 可执行文件。".into());
    }
    let marker = find_version_marker(&head).ok_or("Windows 更新包缺少 R2WX_SHELL_VERSION 标记。")?;
    let expected = parse_version(expected_version).ok_or("无法解析预期版本号。")?;
    let found = parse_version(&marker).ok_or("无法解析更新包内嵌版本号。")?;
    if found != expected {
        return Err(format!("Windows 更新包内嵌版本 {marker} 与清单版本 {expected_version} 不一致。"));
    }
    verify_windows_embedded_payload(artifact, &footer)
}

fn verify_windows_embedded_payload(artifact: &Path, footer: &payload_io::Footer) -> Result<(), String> {
    let f1 = File::open(artifact).map_err(|e| format!("无法重开 Windows 更新包：{e}"))?;
    let digest = payload_io::sha256_reader_with(payload_io::Slice::new(f1, footer.offset, footer.length), &mut |_| {})
        .map_err(|e| format!("校验内嵌载荷 SHA-256 失败：{e}"))?;
    if digest != footer.archive_sha256 {
        return Err("Windows 更新包内嵌载荷 SHA-256 不匹配。".into());
    }
    let f2 = File::open(artifact).map_err(|e| format!("无法打开内嵌 ZIP：{e}"))?;
    let mut archive = zip::ZipArchive::new(payload_io::Slice::new(f2, footer.offset, footer.length))
        .map_err(|e| format!("Windows 更新包内嵌 ZIP 无效：{e}"))?;
    let mut entry = archive
        .by_name(payload_io::MANIFEST_PATH)
        .map_err(|_| "Windows 更新包内嵌清单缺失。")?;
    let raw = read_bounded(&mut entry, 64 * 1024 * 1024, "bundle-manifest.json")?;
    payload_io::check_manifest(&raw, &footer.manifest_sha256)
        .map_err(|e| format!("Windows 更新包内嵌清单校验失败：{e}"))?;
    Ok(())
}

/// 校验预先存在的 `.old` 路径是否确实属于本应用历史备份，拒绝删除无关用户文件。
pub fn is_owned_backup(path: &Path, platform: Platform) -> bool {
    let Ok(meta) = fs::symlink_metadata(path) else {
        return false;
    };
    if meta.file_type().is_symlink() {
        return false;
    }
    match platform {
        Platform::Mac => {
            if !meta.is_dir() {
                return false;
            }
            let plist = path.join("Contents").join("Info.plist");
            let Ok(xml) = fs::read_to_string(plist) else { return false };
            parse_xml_plist_strings(&xml)
                .ok()
                .and_then(|m| m.get("CFBundleIdentifier").cloned())
                .as_deref()
                == Some(identity::APP_ID)
        }
        Platform::Windows => {
            if !meta.is_file() {
                return false;
            }
            let Ok(mut file) = File::open(path) else { return false };
            let Ok(footer) = payload_io::read_footer(&mut file) else { return false };
            let Ok(prefix_len) = usize::try_from(footer.offset) else { return false };
            if prefix_len > 64 * 1024 * 1024 {
                return false;
            }
            let mut head = vec![0u8; prefix_len];
            use std::io::Seek;
            if file.seek(std::io::SeekFrom::Start(0)).and_then(|_| file.read_exact(&mut head)).is_err() {
                return false;
            }
            is_valid_amd64_pe(&head) && find_version_marker(&head).is_some()
        }
        Platform::Other => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn resolves_internal_symlinks_and_rejects_escapes() {
        let ok = resolve_relative_zip_link(
            "App.app/Contents/Resources/python/bin/python3",
            "python3.12",
            "App.app",
        )
        .unwrap();
        assert_eq!(ok, "App.app/Contents/Resources/python/bin/python3.12");
        assert!(resolve_relative_zip_link("App.app/Contents/a", "../../etc/passwd", "App.app").is_err());
        assert!(resolve_relative_zip_link("App.app/Contents/a", "/etc/passwd", "App.app").is_err());
    }

    #[test]
    fn validates_macho_and_amd64_pe_headers() {
        let mut arm64 = [0u8; 32];
        arm64[0..4].copy_from_slice(&MH_MAGIC_64_LE);
        arm64[4..8].copy_from_slice(&CPU_TYPE_ARM64.to_le_bytes());
        arm64[12..16].copy_from_slice(&MH_EXECUTE.to_le_bytes());
        assert!(is_valid_arm64_macho(&arm64));
        assert!(!is_valid_arm64_macho(b"#!/bin/sh\necho ok\n"));

        let mut pe = vec![0u8; 0x80];
        pe[0..2].copy_from_slice(b"MZ");
        pe[0x3C..0x40].copy_from_slice(&0x40u32.to_le_bytes());
        pe[0x40..0x44].copy_from_slice(b"PE\0\0");
        pe[0x44..0x46].copy_from_slice(&PE_MACHINE_AMD64.to_le_bytes());
        pe[0x54..0x56].copy_from_slice(&0x10u16.to_le_bytes());
        pe[0x58..0x5A].copy_from_slice(&PE_OPT_MAGIC_PE32_PLUS.to_le_bytes());
        assert!(is_valid_amd64_pe(&pe));
        pe[0x44..0x46].copy_from_slice(&0x014Cu16.to_le_bytes()); // x86
        assert!(!is_valid_amd64_pe(&pe));
    }

    #[test]
    fn rejects_shell_script_macos_zip_and_bad_plist() {
        let dir = tempfile::tempdir().unwrap();
        let bad_zip = dir.path().join("fake.zip");
        {
            let f = File::create(&bad_zip).unwrap();
            let mut w = zip::ZipWriter::new(f);
            let opts = zip::write::SimpleFileOptions::default().unix_permissions(0o100755);
            w.start_file("ReportToWeChat.app/Contents/Info.plist", opts).unwrap();
            std::io::Write::write_all(&mut w, b"<plist/>").unwrap();
            w.start_file("ReportToWeChat.app/Contents/MacOS/ReportToWeChat", opts).unwrap();
            std::io::Write::write_all(&mut w, b"#!/bin/sh\necho ok\n").unwrap();
            w.finish().unwrap();
        }
        assert!(verify_macos_zip(&bad_zip, "v4.1.0").is_err());
    }
}
