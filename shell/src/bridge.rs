//! 网页与外壳 JS 桥：严格限定 `http://127.0.0.1` 顶层页面，注入 `window.__r2wxShell` 与原生拖放事件推送。

use crate::identity;

pub fn init_script() -> String {
    let version = serde_json::to_string(identity::VERSION_DISPLAY).unwrap_or_else(|_| "\"\"".into());
    format!(
        r#"(() => {{
  if (window !== window.top || location.protocol !== 'http:' || location.hostname !== '127.0.0.1') return;
  const invoke = (cmd, args) => window.__TAURI_INTERNALS__.invoke(cmd, args);
  const copyRichHtml = (html, plain) => {{
    const enc = new TextEncoder();
    const htmlBytes = enc.encode(String(html ?? ''));
    const plainBytes = enc.encode(String(plain ?? ''));
    const buf = new Uint8Array(4 + htmlBytes.length + plainBytes.length);
    new DataView(buf.buffer).setUint32(0, htmlBytes.length, true);
    buf.set(htmlBytes, 4);
    buf.set(plainBytes, 4 + htmlBytes.length);
    return invoke('copy_rich_html', buf);
  }};
  const openExternal = (url) => invoke('open_external', {{ url: String(url ?? '') }});
  const applyUpdate = (payload) => invoke('apply_update', payload || {{}});
  Object.defineProperty(window, '__r2wxShell', {{
    value: Object.freeze({{ version: {version}, copyRichHtml, openExternal, applyUpdate }}),
    configurable: false,
    writable: false,
  }});
}})();"#
    )
}

pub fn native_drop_script(paths: &[String]) -> String {
    let json = serde_json::to_string(paths).unwrap_or_else(|_| "[]".into());
    format!("window.__r2wxNativeDrop && window.__r2wxNativeDrop({json});")
}

pub fn native_drag_state_script(active: bool) -> String {
    format!("window.__r2wxNativeDragState && window.__r2wxNativeDragState({active});")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn init_script_scopes_to_loopback_and_exposes_all_methods() {
        let script = init_script();
        assert!(script.contains("location.hostname !== '127.0.0.1'"));
        assert!(script.contains("__r2wxShell"));
        for cmd in ["copy_rich_html", "open_external", "apply_update"] {
            assert!(script.contains(cmd), "missing command {cmd}");
        }
        assert!(script.contains("setUint32(0, htmlBytes.length, true)"));
    }

    #[test]
    fn drag_drop_scripts_escape_paths_safely() {
        let paths = vec!["/Users/test/报告\"1\".docx".to_string()];
        let drop_js = native_drop_script(&paths);
        assert!(drop_js.contains("__r2wxNativeDrop"));
        assert!(drop_js.contains(r#"\"1\""#));
        assert_eq!(
            native_drag_state_script(true),
            "window.__r2wxNativeDragState && window.__r2wxNativeDragState(true);"
        );
    }

    #[test]
    fn copy_rich_html_encodes_raw_u32_le_frame_in_node() {
        let program = format!(
            "globalThis.window = globalThis; window.top = window;\n\
             globalThis.location = {{ protocol: 'http:', hostname: '127.0.0.1' }};\n\
             let captured = null;\n\
             window.__TAURI_INTERNALS__ = {{ invoke: (cmd, body) => {{ captured = {{ cmd, bytes: Array.from(body) }}; return Promise.resolve(); }} }};\n\
             {}\n\
             window.__r2wxShell.copyRichHtml('<p>文</p>', '文');\n\
             console.log(JSON.stringify(captured));",
            init_script()
        );
        let Ok(out) = std::process::Command::new("node").arg("-e").arg(&program).output() else {
            return;
        };
        assert!(out.status.success(), "{}", String::from_utf8_lossy(&out.stderr));
        let val: serde_json::Value = serde_json::from_slice(&out.stdout).unwrap();
        assert_eq!(val["cmd"], "copy_rich_html");
        let bytes: Vec<u8> = val["bytes"].as_array().unwrap().iter().map(|v| v.as_u64().unwrap() as u8).collect();
        let html = "<p>文</p>".as_bytes();
        let plain = "文".as_bytes();
        let mut expected = (html.len() as u32).to_le_bytes().to_vec();
        expected.extend_from_slice(html);
        expected.extend_from_slice(plain);
        assert_eq!(bytes, expected);
    }
}
