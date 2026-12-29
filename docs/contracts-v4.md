# V4.0 Frozen Cross-Module & Python<->Rust Contracts

Status: **FROZEN (Wave 2)**. Wave 3 workers MUST implement against these exact shapes without altering field names, binary formats, routes, or CLI flags. Changes require coordinator approval.

---

## 1. Application Identity & Binary Markers

| Contract | Value | Owner |
| --- | --- | --- |
| `APP_VERSION` | `"v4.0.0"` | `src/report_to_wechat/__init__.py` |
| App Identifier (`CFBundleIdentifier` / Tauri ID) | `"local.dwss.report-to-wechat"` | `packaging/build_meta.py`, `shell/tauri.conf.json`, `shell/src/identity.rs` |
| Display Name | `"报告转公众号"` | `packaging/build_meta.py` |
| Public GitHub Repository | `"wiwiwiwiwii/dwss-official-account"` | `packaging/build_meta.py`, `shell/src/identity.rs` |
| Shell Binary Version Marker | `R2WX_SHELL_VERSION=<APP_VERSION>\0` (C-string embedded via `#[used]`) | `shell/build.rs`, `shell/release.py` |
| Windows Self-Extracting Footer Magic | `b"R2WX0001"` (8 bytes) | `packaging/build_meta.py`, `shell/src/payload.rs` |
| Windows Self-Extracting Footer Struct | `<8sQQ32s32s` (88 bytes total): `magic(8B)`, `payload_offset(u64 LE)`, `payload_length(u64 LE)`, `archive_sha256(32B)`, `manifest_sha256(32B)` | `packaging/build_meta.py`, `shell/src/payload.rs` |
| Version Sort Key | `(major, minor, patch, is_stable: int, beta_num: int)` where `v4.0.0 beta 3 < v4.0.0 beta 4 < v4.0.0` | `domain/version/`, `shell/src/updater.rs` |
| Filename Stem | `v4.0.0` -> `报告转公众号v4_0`, `v4.0.0 beta 4` -> `报告转公众号v4_0_beta4`, `v3.0.2` -> `报告转公众号v3_0_2` | `packaging/build_meta.py`, `domain/version/` |
| Release Asset Names (ASCII-only) | Windows: `dwss-official-account.exe`; macOS: `dwss-official-account-<tag>-macos-arm64.zip` | `packaging/build_meta.py` |

---

## 2. Application Data Directories & Persisted Files

Both Python (`app/composition.py::resolve_app_paths`) and Rust (`shell/src/layout.rs`) MUST resolve identical paths.

| Purpose | macOS (`macos-arm64`) | Windows (`windows-x64`) |
| --- | --- | --- |
| User Settings | `~/Library/Application Support/报告转公众号/settings.json` | `%APPDATA%\报告转公众号\settings.json` |
| ETA Coefficients | `~/Library/Application Support/报告转公众号/eta-k.json` | `%LOCALAPPDATA%\报告转公众号\eta-k.json` |
| Window Geometry | `~/Library/Application Support/报告转公众号/window.json` | `%LOCALAPPDATA%\报告转公众号\window.json` |
| Update State | `~/Library/Application Support/报告转公众号/update-state.json` | `%LOCALAPPDATA%\报告转公众号\update-state.json` |
| Extracted Runtime | *(bundled inside `.app/Contents/Resources/`)* | `%LOCALAPPDATA%\报告转公众号\runtime\<version>\` |
| Logs Directory | `~/Library/Application Support/报告转公众号/logs/` | `%LOCALAPPDATA%\报告转公众号\logs\` |
| Legacy Cleanup Target | `~/Library/Application Support/报告转公众号/eta.json` (deleted on startup) | `%APPDATA%\报告转公众号\eta.json` (deleted on startup) |

### `eta-k.json` Schema
```json
{
  "model_version": 3,
  "values": {
    "word": [0.95, 1.02],
    "slides": [0.88, 1.05]
  }
}
```
- `ETA_MODEL_VERSION = 3`. Uses platform-separated calibrated profiles (`WINDOWS_ETA_PROFILE` / `MACOS_ETA_PROFILE`) and two-bucket `EtaHistory(word, slides)` (up to 10 records per bucket). Missing or mismatched `model_version` discards stored coefficients (treated as empty `{"word": [], "slides": []}`).

---

## 3. CLI Flags Contract

Preserved flags (supported by both Rust shell forwarding and Python CLI):

| Flag | Behavior |
| --- | --- |
| `-h`, `--help`, `/?` | Print UTF-8 help text to terminal (Windows console attached) and exit 0. |
| `-V`, `--version` | Print `WordToWeChat <APP_VERSION>` and exit 0. |
| `--export-maintenance <DIR>` | Export clean maintenance bundle (`src/`, `shell/`, `packaging/`, `MAINTAINING.md`, `LICENSE`, `pyproject.toml`, `.gitleaks.toml`, `docs/architecture.md`, `docs/contracts-v4.md`, WeChat checklist & validator) into empty/non-existent `<DIR>` and exit 0. |
| `--browser` | Launch workbench in system default browser instead of Tauri WebView. |
| `--no-browser` | Start local HTTP server without opening any window or browser. |
| `--port <PORT>` | Loopback port (`0` = ephemeral random port, default `0`). |
| `--ready-file <PATH>` | Atomically write startup ready JSON to `<PATH>` once HTTP server binds; unlink on clean exit. |
| `--worker [--log <PATH>] ...` | Run isolated conversion worker subprocess. |
| `--no-update-check` | Skip automatic startup update check. |
| `--engine-root <DIR>` | Override directory containing `configs/` and `assets/`. |
| `<FILE>...` | Positional `.doc`/`.docx`/`.pdf`/`.ppt`/`.pptx` paths queued immediately in `auto` mode (max 30, <=100 MB each). |

New V4.0 flags:

| Flag | Owner | Behavior |
| --- | --- | --- |
| `--shell-mode` | Python backend | Disables the 90-second idle auto-exit timer; starts a daemon reader on `sys.stdin` that initiates clean server shutdown upon EOF (prevents orphan Python backends if the shell crashes). |
| `--update-handoff <ready_signal_file> <old_path>` | Rust shell | Skips Windows single-instance lock during self-update swap; once the backend reaches ready state, writes the ready signal file and deletes `<old_path>`. |

---

## 4. `--ready-file` JSON Contract

Written atomically (write temp file + replace) by the Python backend once `127.0.0.1:<port>` is listening:

```json
{
  "url": "http://127.0.0.1:<port>/?token=<tok>",
  "port": 54321,
  "token": "<hex-token>",
  "pid": 12345,
  "version": "v4.0.0"
}
```

- **Security invariant**: `url` and `token` MUST NEVER be written to shell or backend log files.
- **Backend URL auth**: Backend accepts the session token from `/?token=<tok>` (setting an `HttpOnly; SameSite=Strict` session cookie or keeping token-prefixed/header auth for loopback API calls) AND preserves `Host: 127.0.0.1:<port>` + `Origin: http://127.0.0.1:<port>` checks on all routes.

---

## 5. Tauri 2 Shell <-> Frontend Bridge & IPC Commands

`shell/src/bridge.rs` injects `window.__r2wxShell` strictly when `window === window.top && location.protocol === 'http:' && location.hostname === '127.0.0.1'`:

```ts
interface R2wxShellBridge {
  readonly version: string;
  copyRichHtml(html: string, plainText: string): Promise<void>;
  openExternal(url: string): Promise<void>;
  applyUpdate(payload: {
    staged_artifact_path: string;
    manifest_json: string;
    signature_text: string;
    expected_tag: string;
  }): Promise<void>;
}
```

### Tauri IPC Commands (Registered in `shell/build.rs`)

| Command | Capability Scope | Input | Output / Behavior |
| --- | --- | --- | --- |
| `retry_connection` | `status-page` only (`shell/ui/`) | none | Re-attempts backend startup / payload verification repair. |
| `copy_rich_html` | `kernel-page` (`http://127.0.0.1:<port>/*`) | Raw `InvokeBody::Raw(Vec<u8>)`: `u32_le(html_utf8.len()) \|\| html_utf8 \|\| plain_utf8` (NOT JSON string) | macOS: writes `public.html` + `public.utf8-plain-text` to `NSPasteboard`. Windows: writes Win32 `CF_HTML` (exact UTF-8 byte offsets for `StartHTML`/`EndHTML`/`StartFragment`/`EndFragment`) + `CF_UNICODETEXT`. |
| `open_external` | `kernel-page` | `{ url: string }` (`https://` only) | Opens URL in system default browser (`open` / `ShellExecuteW`). Rejects non-HTTPS schemes. |
| `apply_update` | `kernel-page` | `{ staged_artifact_path, manifest_json, signature_text, expected_tag }` | Verifies Ed25519 signature, version > current & == tag, size, SHA-256, platform format, writable target, non-busy backend -> `/api/shutdown` -> same-volume `.old` swap -> spawns new binary with `--update-handoff` -> waits 120s for ready signal -> rolls back on failure. |

### Native Drag & Drop JS Callbacks

Triggered by Tauri `WindowEvent::DragDrop` (native drag-drop handler stays **enabled**):
- `window.__r2wxNativeDragState(active: boolean)` — called on drag enter (`true`), leave (`false`), and drop (`false`).
- `window.__r2wxNativeDrop(paths: string[])` — called with local filesystem paths on drop; frontend routes them through existing path validation and job submission.

---

## 6. Local HTTP API Contract

All endpoints require valid loopback `Host` (`127.0.0.1:<port>`), valid `Origin` (when present), and valid session token. All responses set `Cache-Control: no-store`, `X-Content-Type-Options: nosniff`, `Referrer-Policy: no-referrer`, and strict `Content-Security-Policy`.

### Core Endpoints (Preserved)
- `GET /` — workbench home page (`index.html`)
- `GET /app-icon.ico` — app icon
- `GET /api/status` — `{ dependencies, busy: bool, install, last_job, window_failure }`
- `POST /api/upload` — binary upload (`X-Filename` header, <= 100 MB, total staged <= 500 MB) -> `{ id, name }`
- `POST /api/jobs` — create conversion batch -> `{ id }`
- `GET /api/jobs/<job_id>` — batch progress, logs, ETA (`eta`, `eta_progress`, `eta_high`), item results
- `GET /job/<job_id>` — result preview page (`result.html`)
- `GET /result/<job_id>/<idx>` — rendered WeChat article HTML (**MUST keep `Cache-Control: no-store`**)
- `GET /report/<job_id>/<idx>` — redacted plain-text error report
- `POST /api/cancel`, `POST /api/discard`, `POST /api/install`, `POST /api/heartbeat`, `POST /api/client-release`, `POST /api/result-heartbeat`, `POST /api/release`
- `POST /api/shutdown` — acquires operation lock (400 if busy), sets `closing = True`, shuts down HTTP server gracefully

### Auto-Update Endpoints (New in V4.0)
- `GET /api/update` — returns current `UpdateStatus` JSON without triggering network I/O:
  ```json
  {
    "state": "idle|checking|available|up_to_date|downloading|ready|error",
    "current_version": "v4.0.0",
    "latest_version": "v4.0.1",
    "release_url": "https://github.com/wiwiwiwiwii/dwss-official-account/releases/tag/v4.0.1",
    "notes": "...",
    "skipped_version": null,
    "progress_bytes": 0,
    "total_bytes": 0,
    "staged_artifact_path": null,
    "manifest_json": null,
    "signature_text": null,
    "expected_tag": null,
    "error": null
  }
  ```
- `POST /api/update/check` — triggers an asynchronous check against `releases/latest` (fetches `update-manifest.json` and `update-manifest.json.minisig`), returns current `UpdateStatus`.
- `POST /api/update/skip` — body `{"version": "<tag>"}`; records `skipped_version` in `update-state.json`, returns updated `UpdateStatus`.
- `POST /api/update/download` — validates manifest asset URL against allowlist, downloads platform artifact to a staging directory with byte progress, verifies `size_bytes` and `sha256`, transitions state to `"ready"` with `staged_artifact_path`, `manifest_json`, `signature_text`, `expected_tag`. Refuses if a conversion is active (`409` / `400`).

---

## 7. Auto-Update Manifest & Signature Contract

Published alongside platform binaries on each GitHub Release (`releases/latest`):
- `update-manifest.json`
- `update-manifest.json.minisig` (Ed25519 minisign signature over exact `update-manifest.json` bytes)

### `update-manifest.json` Schema
```json
{
  "version": "v4.0.0",
  "tag": "v4.0.0",
  "notes": "Release highlights",
  "published_at": "2026-12-27T00:00:00Z",
  "assets": {
    "macos-arm64": {
      "filename": "dwss-official-account-v4.0.0-macos-arm64.zip",
      "url": "https://github.com/wiwiwiwiwii/dwss-official-account/releases/download/v4.0.0/dwss-official-account-v4.0.0-macos-arm64.zip",
      "sha256": "<64-char lowercase hex>",
      "size_bytes": 12345678
    },
    "windows-x64": {
      "filename": "dwss-official-account.exe",
      "url": "https://github.com/wiwiwiwiwii/dwss-official-account/releases/download/v4.0.0/dwss-official-account.exe",
      "sha256": "<64-char lowercase hex>",
      "size_bytes": 23456789
    }
  }
}
```

### Validation & Security Invariants
1. Initial asset URL MUST begin with `https://github.com/wiwiwiwiwii/dwss-official-account/releases/download/`.
2. Release page URL MUST begin with `https://github.com/wiwiwiwiwii/dwss-official-account/releases/tag/` (else fallback to `https://github.com/wiwiwiwiwii/dwss-official-account/releases/latest`).
3. Download redirects MUST use `https://` and host matching `github.com` or `*.githubusercontent.com`.
4. `manifest.version == manifest.tag` and `version_sort_key(manifest.version) > version_sort_key(APP_VERSION)`.
5. Rust `apply_update` independently re-verifies Ed25519 signature, version comparison, exact file size, SHA-256, and platform binary format (macOS `.zip` containing a valid `.app` bundle; Windows PE `MZ` + `R2WX0001` footer + `R2WX_SHELL_VERSION` marker).

---

## 8. Encoding & Performance Signatures (Opus Decision 5)

- **Slide vs Word PNG encoding (`A-2`)**:
  - Default image encoding keeps `optimize=True` (Word output `< 9 MiB` remains byte-identical to v3.0.2).
  - Slide encoder passes explicit `compress_level=6` for initial pass; if any tier (including 1080px final tier) exceeds `9 * 1024 * 1024` bytes, PNG pages are re-encoded with `optimize=True` before stepping down width.
  - Early-stop / skip-reopt condition: `jpeg_bytes + png_bytes / 1.15 > 9 * 1024 * 1024`.
- **RGB passthrough (`A-8`)**: never passthrough an RGB image whose Pillow `info` contains `"transparency"`.
- **Slide parallelism (`A-1`)**: `pypdfium2` document/page access stays on the main thread; PNG/JPEG quantization & encoding fans out across at most 4 worker threads.
- **Non-Soochow Word generic body fallback**: when a Word document lacks Soochow template markers or fails template-specific extraction, the worker emits `[BUDGET] word_generic <step>` (or JSON `[budget] {"kind": "word_generic", "step": <n>}`), exports plain body HTML without generating a table of contents, outputs a warning banner, and skips updating `eta-k.json`.
