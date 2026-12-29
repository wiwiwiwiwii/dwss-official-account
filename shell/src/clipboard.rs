//! 原生富文本剪贴板写入（`copy_rich_html`）：
//! 接收原始二进制载荷 `u32_le_html_len + html_utf8 + plain_utf8`，
//! macOS 经 `NSPasteboard` 写入 `public.html` + `public.utf8-plain-text`，
//! Windows 经 Win32 写入标准 UTF-8 字节偏移 `CF_HTML` + `CF_UNICODETEXT`。

use std::{
    str,
    sync::{
        atomic::{AtomicU64, Ordering},
        Mutex,
    },
};

/// 串行化原生剪贴板写入并丢弃已被后续复制请求取代的过期任务。
pub struct WriteSerializer {
    latest_seq: AtomicU64,
    lock: Mutex<()>,
}

impl WriteSerializer {
    pub const fn new() -> Self {
        Self {
            latest_seq: AtomicU64::new(0),
            lock: Mutex::new(()),
        }
    }

    pub fn next_seq(&self) -> u64 {
        self.latest_seq.fetch_add(1, Ordering::SeqCst) + 1
    }

    pub fn is_latest(&self, seq: u64) -> bool {
        self.latest_seq.load(Ordering::SeqCst) == seq
    }

    pub fn run_if_latest<F>(&self, seq: u64, write_fn: F) -> Result<bool, String>
    where
        F: FnOnce() -> Result<(), String>,
    {
        if !self.is_latest(seq) {
            return Ok(false);
        }
        let _guard = self.lock.lock().unwrap_or_else(|e| e.into_inner());
        if !self.is_latest(seq) {
            return Ok(false);
        }
        write_fn()?;
        Ok(true)
    }
}

impl Default for WriteSerializer {
    fn default() -> Self {
        Self::new()
    }
}

static WRITE_SERIALIZER: WriteSerializer = WriteSerializer::new();

pub fn next_write_seq() -> u64 {
    WRITE_SERIALIZER.next_seq()
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RichHtmlPayload<'a> {
    pub html: &'a str,
    pub plain: &'a str,
}

pub fn decode_payload(raw: &[u8]) -> Result<RichHtmlPayload<'_>, String> {
    if raw.len() < 4 {
        return Err("剪贴板载荷过短。".into());
    }
    let html_len = u32::from_le_bytes([raw[0], raw[1], raw[2], raw[3]]) as usize;
    let body = &raw[4..];
    if html_len > body.len() {
        return Err("剪贴板 HTML 长度越界。".into());
    }
    let html = str::from_utf8(&body[..html_len]).map_err(|_| "剪贴板 HTML 不是有效 UTF-8。")?;
    let plain = str::from_utf8(&body[html_len..]).map_err(|_| "剪贴板纯文本不是有效 UTF-8。")?;
    Ok(RichHtmlPayload { html, plain })
}

/// 构造 Windows `CF_HTML` 格式文本，四个偏移全部按 UTF-8 字节精确计算；
/// 额外预留 1 字节容量，使追加末尾 NUL 时不再触发 2 倍重分配。
pub fn format_cf_html(html: &str) -> String {
    const PREFIX: &str = "<html><body>\r\n<!--StartFragment-->";
    const SUFFIX: &str = "<!--EndFragment-->\r\n</body></html>\r\n";
    let header_len = format_cf_header(0, 0, 0, 0).len();
    let start_html = header_len;
    let start_fragment = start_html + PREFIX.len();
    let end_fragment = start_fragment + html.len();
    let end_html = end_fragment + SUFFIX.len();
    let header = format_cf_header(start_html, end_html, start_fragment, end_fragment);
    let mut out = String::with_capacity(end_html + 1);
    out.push_str(&header);
    out.push_str(PREFIX);
    out.push_str(html);
    out.push_str(SUFFIX);
    out
}

/// 构造以 NUL 结尾的 `CF_HTML` 字节缓冲，直接复用 `format_cf_html` 预留容量。
pub fn format_cf_html_nul_bytes(html: &str) -> Vec<u8> {
    let mut bytes = format_cf_html(html).into_bytes();
    bytes.push(0);
    bytes
}

/// 将纯文本编码为以 NUL 结尾的 UTF-16LE 字节流，按上界一次预分配避免反复扩容。
pub fn encode_utf16_nul_le(plain: &str) -> Vec<u8> {
    let mut out = Vec::with_capacity((plain.len() + 1) * 2);
    for unit in plain.encode_utf16() {
        out.extend_from_slice(&unit.to_le_bytes());
    }
    out.extend_from_slice(&0u16.to_le_bytes());
    out
}

fn format_cf_header(start_html: usize, end_html: usize, start_fragment: usize, end_fragment: usize) -> String {
    format!(
        "Version:0.9\r\nStartHTML:{start_html:010}\r\nEndHTML:{end_html:010}\r\nStartFragment:{start_fragment:010}\r\nEndFragment:{end_fragment:010}\r\n"
    )
}

pub fn write_raw_payload_sequenced(seq: u64, raw: &[u8], hwnd_raw: Option<isize>) -> Result<(), String> {
    if !WRITE_SERIALIZER.is_latest(seq) {
        return Ok(());
    }
    let payload = decode_payload(raw)?;
    let _ = WRITE_SERIALIZER.run_if_latest(seq, || write_rich_html_unlocked(payload.html, payload.plain, hwnd_raw))?;
    Ok(())
}

pub fn write_rich_html(html: &str, plain: &str, hwnd_raw: Option<isize>) -> Result<(), String> {
    let seq = next_write_seq();
    let _ = WRITE_SERIALIZER.run_if_latest(seq, || write_rich_html_unlocked(html, plain, hwnd_raw))?;
    Ok(())
}

fn write_rich_html_unlocked(html: &str, plain: &str, hwnd_raw: Option<isize>) -> Result<(), String> {
    #[cfg(target_os = "macos")]
    {
        let _ = hwnd_raw;
        write_macos(html, plain)
    }
    #[cfg(windows)]
    {
        write_windows(html, plain, hwnd_raw)
    }
    #[cfg(not(any(target_os = "macos", windows)))]
    {
        let _ = (html, plain, hwnd_raw);
        Err("当前平台不支持原生剪贴板写入。".into())
    }
}

#[cfg(target_os = "macos")]
fn write_macos(html: &str, plain: &str) -> Result<(), String> {
    objc2::rc::autoreleasepool(|_| {
        let pasteboard = objc2_app_kit::NSPasteboard::generalPasteboard();
        write_to_pasteboard(&pasteboard, html, plain)
    })
}

#[cfg(target_os = "macos")]
fn write_to_pasteboard(pasteboard: &objc2_app_kit::NSPasteboard, html: &str, plain: &str) -> Result<(), String> {
    use objc2_foundation::{NSData, NSString};

    pasteboard.clearContents();
    if !html.is_empty() {
        let html_type = NSString::from_str("public.html");
        let html_data = NSData::with_bytes(html.as_bytes());
        if !pasteboard.setData_forType(Some(&html_data), &html_type) {
            return Err("写入 macOS 剪贴板 HTML 失败。".into());
        }
    }
    let plain_type = NSString::from_str("public.utf8-plain-text");
    if !pasteboard.setString_forType(&NSString::from_str(plain), &plain_type) {
        return Err("写入 macOS 剪贴板纯文本失败。".into());
    }
    Ok(())
}

#[cfg(windows)]
fn prepare_cf_html(html: &str) -> Result<Option<(u32, Vec<u8>)>, String> {
    use windows::{core::HSTRING, Win32::System::DataExchange::RegisterClipboardFormatW};

    if html.is_empty() {
        return Ok(None);
    }
    let fmt = unsafe { RegisterClipboardFormatW(&HSTRING::from("HTML Format")) };
    if fmt == 0 {
        return Err("无法注册 Windows CF_HTML 剪贴板格式。".into());
    }
    Ok(Some((fmt, format_cf_html_nul_bytes(html))))
}

#[cfg(windows)]
fn write_windows(html: &str, plain: &str, hwnd_raw: Option<isize>) -> Result<(), String> {
    use std::time::Duration;
    use windows::Win32::{
        Foundation::HWND,
        System::{
            DataExchange::{CloseClipboard, EmptyClipboard, OpenClipboard},
            Ole::CF_UNICODETEXT,
        },
    };

    let raw_hwnd = hwnd_raw.filter(|&h| h != 0).ok_or("无法获取窗口句柄，无法写入剪贴板。")?;
    let owner_hwnd = HWND(raw_hwnd as *mut _);
    let cf_html = prepare_cf_html(html)?;
    let wide_bytes = encode_utf16_nul_le(plain);

    let mut opened = false;
    for _ in 0..5 {
        if unsafe { OpenClipboard(Some(owner_hwnd)) }.is_ok() {
            opened = true;
            break;
        }
        std::thread::sleep(Duration::from_millis(20));
    }
    if !opened {
        return Err("无法打开 Windows 剪贴板（可能正被其他程序占用）。".into());
    }
    let result = (|| -> Result<(), String> {
        unsafe { EmptyClipboard() }.map_err(|e| format!("清空剪贴板失败：{e}"))?;
        if let Some((fmt, bytes)) = cf_html {
            put_clipboard_bytes(fmt, &bytes)?;
        }
        put_clipboard_bytes(CF_UNICODETEXT.0 as u32, &wide_bytes)?;
        Ok(())
    })();
    unsafe {
        let _ = CloseClipboard();
    }
    result
}

#[cfg(windows)]
fn put_clipboard_bytes(format: u32, data: &[u8]) -> Result<(), String> {
    use windows::Win32::{
        Foundation::{GlobalFree, HANDLE},
        System::{
            DataExchange::SetClipboardData,
            Memory::{GlobalAlloc, GlobalLock, GlobalUnlock, GMEM_MOVEABLE},
        },
    };

    unsafe {
        let mem = GlobalAlloc(GMEM_MOVEABLE, data.len()).map_err(|e| format!("分配剪贴板内存失败：{e}"))?;
        let ptr = GlobalLock(mem) as *mut u8;
        if ptr.is_null() {
            let _ = GlobalFree(Some(mem));
            return Err("锁定剪贴板内存失败。".into());
        }
        std::ptr::copy_nonoverlapping(data.as_ptr(), ptr, data.len());
        let _ = GlobalUnlock(mem);
        if SetClipboardData(format, Some(HANDLE(mem.0))).is_err() {
            let _ = GlobalFree(Some(mem));
            return Err("写入剪贴板数据失败。".into());
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decodes_raw_binary_payload() {
        let html = "<section><p>东吴商社</p></section>";
        let plain = "东吴商社";
        let mut raw = (html.len() as u32).to_le_bytes().to_vec();
        raw.extend_from_slice(html.as_bytes());
        raw.extend_from_slice(plain.as_bytes());
        let decoded = decode_payload(&raw).unwrap();
        assert_eq!(decoded, RichHtmlPayload { html, plain });
        assert!(decode_payload(&[1, 2]).is_err());
        assert!(decode_payload(&[99, 0, 0, 0, b'a']).is_err());
    }

    #[test]
    fn cf_html_offsets_match_exact_utf8_bytes() {
        let html = "<p>中文报告 · 2026年深度</p>";
        let formatted = format_cf_html(html);
        let read_offset = |name: &str| -> usize {
            let line = formatted.lines().find(|l| l.starts_with(name)).unwrap();
            line.split_once(':').unwrap().1.trim().parse().unwrap()
        };
        let start_html = read_offset("StartHTML");
        let end_html = read_offset("EndHTML");
        let start_frag = read_offset("StartFragment");
        let end_frag = read_offset("EndFragment");
        let bytes = formatted.as_bytes();
        assert_eq!(end_html, bytes.len());
        assert!(formatted.capacity() > bytes.len());
        assert!(std::str::from_utf8(&bytes[start_html..end_html]).unwrap().starts_with("<html><body>"));
        assert_eq!(std::str::from_utf8(&bytes[start_frag..end_frag]).unwrap(), html);

        let nul_bytes = format_cf_html_nul_bytes(html);
        assert_eq!(nul_bytes.len(), bytes.len() + 1);
        assert_eq!(nul_bytes.last(), Some(&0));
        assert!(nul_bytes.capacity() < nul_bytes.len() * 2);

        let wide = encode_utf16_nul_le("A东吴😀");
        let expected: Vec<u8> = "A东吴😀".encode_utf16().chain([0]).flat_map(u16::to_le_bytes).collect();
        assert_eq!(wide, expected);
    }

    #[cfg(target_os = "macos")]
    #[test]
    fn macos_private_pasteboard_writes_html_and_plain_text() {
        use objc2_app_kit::NSPasteboard;
        use objc2_foundation::NSString;

        let pb = NSPasteboard::pasteboardWithUniqueName();
        let html = "<section><p>东吴研报测试</p></section>";
        let plain = "东吴研报测试";
        write_to_pasteboard(&pb, html, plain).unwrap();
        let read_html = pb.stringForType(&NSString::from_str("public.html")).unwrap().to_string();
        let read_plain = pb.stringForType(&NSString::from_str("public.utf8-plain-text")).unwrap().to_string();
        assert_eq!(read_html, html);
        assert_eq!(read_plain, plain);

        write_to_pasteboard(&pb, "", "仅标题文本").unwrap();
        assert!(pb.stringForType(&NSString::from_str("public.html")).is_none());
        let plain_only = pb.stringForType(&NSString::from_str("public.utf8-plain-text")).unwrap().to_string();
        assert_eq!(plain_only, "仅标题文本");
    }

    #[test]
    fn write_serializer_skips_stale_requests_and_serializes_concurrent_writes() {
        use std::sync::{mpsc, Arc};

        let gate = Arc::new(WriteSerializer::new());
        let seq1 = gate.next_seq();
        let seq2 = gate.next_seq();
        let written = Arc::new(Mutex::new(Vec::<u64>::new()));

        // Out-of-order: seq2 executes first; stale seq1 must be skipped without writing.
        let w2 = written.clone();
        assert!(gate
            .run_if_latest(seq2, || {
                w2.lock().unwrap().push(seq2);
                Ok(())
            })
            .unwrap());
        let w1 = written.clone();
        assert!(!gate
            .run_if_latest(seq1, || {
                w1.lock().unwrap().push(seq1);
                Ok(())
            })
            .unwrap());
        assert_eq!(*written.lock().unwrap(), vec![seq2]);

        // Overlapping: seq3 holds the lock while seq4 waits and seq5 supersedes seq4.
        let seq3 = gate.next_seq();
        let (entered_tx, entered_rx) = mpsc::channel();
        let (release_tx, release_rx) = mpsc::channel();
        let g3 = gate.clone();
        let w3 = written.clone();
        let t3 = std::thread::spawn(move || {
            g3.run_if_latest(seq3, || {
                entered_tx.send(()).unwrap();
                release_rx.recv().unwrap();
                w3.lock().unwrap().push(seq3);
                Ok(())
            })
            .unwrap()
        });
        entered_rx.recv().unwrap();

        let seq4 = gate.next_seq();
        let g4 = gate.clone();
        let w4 = written.clone();
        let t4 = std::thread::spawn(move || {
            g4.run_if_latest(seq4, || {
                w4.lock().unwrap().push(seq4);
                Ok(())
            })
            .unwrap()
        });
        std::thread::sleep(std::time::Duration::from_millis(20));

        let seq5 = gate.next_seq();
        release_tx.send(()).unwrap();
        assert!(t3.join().unwrap());
        assert!(!t4.join().unwrap());

        let w5 = written.clone();
        assert!(gate
            .run_if_latest(seq5, || {
                w5.lock().unwrap().push(seq5);
                Ok(())
            })
            .unwrap());
        assert_eq!(*written.lock().unwrap(), vec![seq2, seq3, seq5]);
    }

    #[cfg(target_os = "macos")]
    #[test]
    fn macos_background_thread_autoreleasepool_writes_cleanly() {
        let done = std::thread::spawn(|| {
            objc2::rc::autoreleasepool(|_| {
                let pb = objc2_app_kit::NSPasteboard::pasteboardWithUniqueName();
                write_to_pasteboard(&pb, "<p>池内写入</p>", "池内写入").unwrap();
                let plain = pb
                    .stringForType(&objc2_foundation::NSString::from_str("public.utf8-plain-text"))
                    .unwrap()
                    .to_string();
                assert_eq!(plain, "池内写入");
            });
        })
        .join();
        assert!(done.is_ok());
    }
}
