# Architecture (`report_to_wechat` V4.0)

## Overview

V4.0 unifies Windows x64 and macOS arm64 into a single Python package (`src/report_to_wechat/`) wrapped by a native Rust Tauri 2 desktop shell (`shell/`) and cross-platform packaging tools (`packaging/`).

- **Desktop shell (`shell/`)**: Rust + Tauri 2 (`tauri 2.12`, vendored `wry`, zero Tauri plugins). Manages window lifecycle, splash/status page, WebView (`incognito(true)`), native drag-drop (`WindowEvent::DragDrop`), native rich-HTML clipboard (`copy_rich_html`), stdin-EOF supervised Python kernel launch, Windows self-extracting payload (`R2WX0001`), and Ed25519 minisign self-update (`apply_update`).
- **Python backend (`src/report_to_wechat/`)**: Strict three-layer architecture (`app -> adapters -> domain`) enforcing pure, 100%-covered domain logic and humble I/O adapters. Bundled web UI (`web/`), mode configs (`configs/`), and icons/assets (`assets/`) live inside `src/report_to_wechat/`.
- **Thin entrypoints (`src/app.py`, `src/convert_worker.py`)**: `<= 30`-line forwarders dispatching `--worker` early (W6 lazy imports) to `report_to_wechat.app.worker_cli` and all other invocations to `report_to_wechat.app.cli`.
- **Packaging (`packaging/`)**: Single owner of version stem naming, maintenance package inventory (`src/`, `shell/`, `packaging/`, public docs), and native macOS (`packaging/macos/`) + Windows (`packaging/windows/`) build scripts.

## Module Map

### `src/report_to_wechat/domain/` (Pure business logic — 100% line & branch coverage)
Zero I/O, zero wall clock/random/env/pathlib/subprocess/socket imports, zero third-party frameworks (enforced by `src/report_to_wechat/domain/ruff.toml` and `pyproject.toml`).

| Subpackage | Responsibility |
| --- | --- |
| `domain/version/` | Version parsing (`vX.Y.Z`, `vX.Y.Z beta N`), ordering (`beta 1 < beta 2 < stable`), filename stem generation. |
| `domain/titles/` | Word title assembly (prefix, ticker removal, type dedup, separator toggles, fallback) and slide page-1 title selection. |
| `domain/job_policy/` | Mode validation, batch/file size limits, persisted settings schema, drop-path filtering, auto-update manifest & URL allowlist validation. |
| `domain/wechat_style/` | Owns `WECHAT_FONT_FAMILY`, config merging, PPI validation, caption/source patterns, TOC selection and summary rendering. Structured cover detection uses `domain/titles.strip_stock_ticker` to recognize company headings. |
| `domain/eta/` | Per-step workload estimation, prior/shrinkage, residual-quantile tiering, monotonic progress curve, versioned `eta-k.json` (`model_version = 2`). |
| `domain/forecast/` | Trailing `三大财务预测表` heading predicate, problem-block accounting, summary+forecast metadata rules. |
| `domain/self_check/` | Caption number reconciliation, body text envelope check, slide page-count check, A-2 size-budget lower-bound tier decision. |
| `domain/diagnostics/` | Cross-platform failure hints, warning extraction, unified Windows+POSIX path redaction, redacted error report formatting. |

### `src/report_to_wechat/app/` (Orchestration, contracts & composition root)

| Module | Responsibility |
| --- | --- |
| `app/ports.py` | Frozen cross-module Protocols, immutable DTOs, enums, and domain/pipeline errors (`PlatformHost`, 3-method `WordDocumentHost`, `WordProbeResult`, `WordHtmlExportResult`, `SlideExporter`, `DesktopWindow`, `FontResolver`, `UpdateFetcher`, `CommentVerificationError`, `AppPaths`, `UpdateManifest`, etc.). |
| `app/composition.py` | Composition root and **only** Python module permitted to inspect `sys.platform`. Resolves platform paths and lazily wires concrete adapters and services (`AppContainer`, `Workbench`, `UpdaterService`, `create_word_host_factory`). |
| `app/metadata_io.py` | Fail-soft worker metadata JSON writer shared by Word and slide pipelines. |
| `app/cli.py` | Main CLI entry (`--help`, `--version`, `--export-maintenance`, `--browser`, `--no-browser`, `--port`, `--ready-file`, `--shell-mode`, `--no-update-check`, `--worker`, file args). |
| `app/worker_cli.py` | Isolated conversion worker CLI entry (lazy W6 slide/Word dispatch + JSONL `--batch-manifest` support). |
| `app/http_server.py` | Local loopback HTTP server (`127.0.0.1`), token/Host/Origin/CSP validation, result streaming (`Cache-Control: no-store`), and `/api/update*` endpoints. |
| `app/workbench/` | Decomposed workbench orchestration (`service.py`, `runner.py`, `state.py`, `environment.py`, `eta_store.py`, `upload_store.py`) implementing W1 dependency caching, W2 bytes/disk-spill HTML storage, W3 streaming uploads, and W11 lazy orphan cleanup. |
| `app/updater_service.py` | 24-hour throttled GitHub release checks, skipped-version persistence, manifest validation, and SHA-256 verified artifact staging. |
| `app/dependency_installer.py` | Source-mode Python dependency downloader/installer (PyPI primary + Tsinghua mirror fallback). |
| `app/maintenance.py` | `--export-maintenance` bundle exporter and console-aware CLI argument parser. |
| `app/word_planning.py` | Pre-execution Word planning: OOXML detection, cover-title & summary pre-extraction, and `needs_word` gating before host launch. |
| `app/word_pipeline.py` | Word conversion orchestration across office-free `.docx` summary and native Word modes (body/weekly/forecast/TOC), single-open TOC+HTML export, `.docx` probe + OOXML fallbacks, and A-8 size budgeting. |
| `app/slide_pipeline.py` | PDF/PPT/PPTX conversion orchestration, A-1 bounded 4-thread parallel encoding (main-thread pdfium), page self-check, and A-2 size budgeting. |

### `src/report_to_wechat/adapters/` (Humble I/O & third-party wrappers)

| Module | Responsibility |
| --- | --- |
| `adapters/ooxml/` | Bounded ZIP/XML reading (`zip_guard`, `docx_inspector`, `docx_captions`, `docx_titles`, `docx_styles`, `docx_runs`, `docx_summary`, `docx_toc`, `pptx_inspector`, `chart_guards`, `chart_relink` with A-6 `ZIP_STORED` rewrite). |
| `adapters/image_render/` | Pillow renderers (`fonts`, `png_flatten`, `image_codec` with ADR-007 `cascade_v2`, `image_budget` with A-1/A-2/A-8, `table_renderer` with A-7 parallel rendering, `toc_renderer`, `valuation_parser`, `valuation_renderer`, `weekly_heading`). |
| `adapters/html_cleaner/` | BeautifulSoup/lxml HTML cleaning (`cleaner`, `block_tree`, `figure_extractor`, `heading_renderer`, `inline_renderer`, `table_spec`, `table_renderer_bridge`, `asset_inliner`, `config_loader`, `postprocess`, `models`). |
| `adapters/word_win_com/` | Windows Word COM automation (`protocols`, `session`, `doc_ops`, `host` A-5 handle reuse & `WinComWordHost`). |
| `adapters/word_mac_applescript/` | macOS Microsoft Word AppleScript host (`scripts`, `lifecycle` with `flock` + `owner.json` recovery, `host` for sandboxed file transfers, `exported_html` for Word placeholder removal and text-box diagnostics). |
| `adapters/ppt_win_com.py` | Windows PowerPoint COM PDF export, macro security, Win32 process/window guards and batch session reuse. Calls `ppt_win_open.open_repaired` only after a failed ordinary open. |
| `adapters/ppt_win_open.py` | PowerPoint COM application and presentation protocols, optional read-only `Open2007` repair and error translation. |
| `adapters/ppt_mac_applescript.py` | macOS PowerPoint AppleScript sandboxed PDF exporter (A-3 2-call critical path, async close, batch reuse, orphan cleanup). |
| `adapters/pdf_pdfium.py` | Main-thread-guarded `pypdfium2` PDF page rasterizer and page-1 styled text line extractor. |
| `adapters/platform_windows.py` | Windows registry Office checks, W8 Win32 `ctypes` process/window reaping, long-path handling, diagnostic env lines, alert dialogs. |
| `adapters/platform_macos.py` | macOS bundle/Spotlight Office checks, process tree termination, injected orphan-cleanup callback. |
| `adapters/window_browser.py` | `BrowserDesktopWindow` (default browser fallback) and `ShellManagedWindow` (Tauri shell lifecycle). |
| `adapters/github_release.py` | GitHub `releases/latest` + `update-manifest.json` + `.minisig` HTTPS fetcher and allowlisted streaming downloader. |

### `shell/` (Rust Tauri 2 Desktop Shell)
Modular crates under `shell/src/` (`identity`, `cli`, `layout`, `logging`, `http`, `process*`, `payload*`, `geometry`, `clipboard`, `updater*`, `bridge`, `platform/*`, `window`, `lifecycle`, `commands`). Every Rust file targets `<= 500` lines and every function `<= 50` lines.

### `packaging/` & `tools/`
- `packaging/build_meta.py`: Version stem naming, Windows version quad, release asset names, maintenance package inventory.
- `packaging/macos/` & `packaging/windows/`: Self-contained native macOS arm64 (`.app`/`.zip`/`.dmg`) and Windows x64 (`R2WX0001` single-EXE) packaging pipelines.
- `tools/verify.py`: Single verification runner (format, lint, mypy, size limits, import-linter, vulture, gitleaks, pytest + coverage + 100% domain gate + diff-cover).
- `tools/check_size_limits.py`: Clean Code hysteresis size and complexity gate.

## Import Boundaries

Enforced by `pyproject.toml` (`[tool.importlinter]`) and `src/report_to_wechat/domain/ruff.toml`:
- **Layers**: `report_to_wechat.app` -> `report_to_wechat.adapters` -> `report_to_wechat.domain` (adapters may import frozen contracts from `report_to_wechat.app.ports`; `app.ports` cannot import `adapters` or `app.composition`).
- **Acyclic siblings**: sibling packages inside `domain/` and inside `adapters/` must form a DAG (no mutual cycles).
- **Domain isolation**: `domain/` cannot import `app`, `adapters`, I/O stdlib (`pathlib`, `subprocess`, `socket`, `urllib`, `http`), or third-party frameworks (`bs4`, `PIL`, `docx`, `pypdfium2`, `lxml`, `win32com`).
- **Platform isolation**: `sys.platform` is restricted exclusively to `app/composition.py`.

## Data Ownership

| Data | Owner | Persistence Location |
| --- | --- | --- |
| `APP_VERSION` | `src/report_to_wechat/__init__.py` | Read by `packaging/build_meta.py` and `shell/build.rs`. |
| User settings (`settings.json`) | `domain/job_policy` (schema) + `app/workbench` (I/O) | macOS: `~/Library/Application Support/报告转公众号/settings.json`; Windows: `%APPDATA%\报告转公众号\settings.json`. |
| ETA coefficients (`eta-k.json`) | `domain/eta` (`model_version = 2`) + `app/workbench/eta_store.py` | macOS: `~/Library/Application Support/报告转公众号/eta-k.json`; Windows: `%LOCALAPPDATA%\报告转公众号\eta-k.json`. |
| Window geometry (`window.json`) | `shell/src/geometry.rs` | macOS: `~/Library/Application Support/报告转公众号/window.json`; Windows: `%LOCALAPPDATA%\报告转公众号\window.json`. |
| Update state (`update-state.json`) | `app/updater_service.py` | macOS: `~/Library/Application Support/报告转公众号/update-state.json`; Windows: `%LOCALAPPDATA%\报告转公众号\update-state.json`. |
| Windows runtime payload | `shell/src/payload.rs` | `%LOCALAPPDATA%\报告转公众号\runtime\<version>\`. |
| Shell logs | `shell/src/logging.rs` | macOS: `~/Library/Application Support/报告转公众号/logs/`; Windows: `%LOCALAPPDATA%\报告转公众号\logs\`. |

## Entry Points

- Desktop app (packaged): Rust shell binary (`shell/src/main.rs`) -> spawns Python backend with `--shell-mode --ready-file <path>` and piped stdin.
- Source / headless / CLI: `python3 -m report_to_wechat.app.cli` or thin `python3 src/app.py` (with `--browser`, `--no-browser`, `--export-maintenance`, `--version`, `--help`, `--worker`, or file arguments).
- Isolated worker: `python3 -m report_to_wechat.app.worker_cli` or thin `python3 src/convert_worker.py`.
- Verification: `python3 tools/verify.py`.
