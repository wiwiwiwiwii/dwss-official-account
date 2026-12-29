"""Application CLI entry point preserving all v3 flags and adding `--shell-mode`.

Never inspects `sys.platform` directly (platform selection delegates to
`app.composition.detect_platform_kind`). Dispatches `--worker` early before
loading HTTP server state (W6).
"""

from __future__ import annotations

import argparse
import importlib
import json
import os
import secrets
import sys
import threading
import time
import traceback
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import TYPE_CHECKING, BinaryIO, Protocol, runtime_checkable

from report_to_wechat import APP_VERSION
from report_to_wechat.app.composition import console_attacher

if TYPE_CHECKING:
    from report_to_wechat.app.composition import AppContainer
    from report_to_wechat.app.http_server import WorkbenchHTTPServer
    from report_to_wechat.app.maintenance import ConsoleArgumentParser
    from report_to_wechat.app.ports import PlatformHost, PlatformKind, ReadyPayload
    from report_to_wechat.app.updater_service import UpdaterService
    from report_to_wechat.app.workbench import Workbench
    from report_to_wechat.domain.job_policy import DropCandidate


def _normalize_collision_path(path: Path) -> str:
    return os.path.normcase(os.path.realpath(str(path.expanduser())))


def _extract_worker_protected_paths(worker_args: Sequence[str]) -> list[Path]:
    flags = {"--source", "--batch-manifest", "--output", "--metadata", "--meta"}
    protected: list[Path] = []
    idx = 0
    while idx < len(worker_args):
        arg = worker_args[idx]
        if arg in flags and idx + 1 < len(worker_args):
            protected.append(Path(worker_args[idx + 1]))
            idx += 2
            continue
        if "=" in arg:
            flag, value = arg.split("=", 1)
            if flag in flags and value:
                protected.append(Path(value))
        idx += 1
    return protected


def _reject_path_collision(
    target: Path, protected: Sequence[Path], flag_name: str
) -> None:
    target_norm = _normalize_collision_path(target)
    for item in protected:
        if _normalize_collision_path(item) == target_norm:
            raise SystemExit(f"错误：{flag_name} 路径不能与输入或输出文件相同。")


def _extract_log_arg(worker_args: list[str]) -> Path | None:
    for idx, arg in enumerate(worker_args):
        if arg == "--log":
            if idx + 1 >= len(worker_args):
                raise SystemExit("--log requires a file path")
            path = Path(worker_args[idx + 1])
            del worker_args[idx : idx + 2]
            return path
        if arg.startswith("--log="):
            raw = arg.split("=", 1)[1]
            if not raw:
                raise SystemExit("--log requires a file path")
            del worker_args[idx]
            return Path(raw)
    return None


@runtime_checkable
class _WorkerMainFn(Protocol):
    def __call__(self, argv: list[str] | None = None) -> int: ...


def dispatch_worker_if_requested(argv: Sequence[str]) -> int | None:
    """W6: dispatch `--worker [--log <path>] ...` early without loading workbench/HTTP."""
    items = list(argv)
    if "--worker" not in items:
        return None
    worker_args = [arg for arg in items[1:] if arg != "--worker"]
    log_path = _extract_log_arg(worker_args)
    log_handle = None
    if log_path is not None:
        _reject_path_collision(
            log_path, _extract_worker_protected_paths(worker_args), "--log"
        )
        log_handle = log_path.open("w", encoding="utf-8", buffering=1)
        sys.stdout = log_handle
        sys.stderr = log_handle
    try:
        module = importlib.import_module("report_to_wechat.app.worker_cli")
        entry: object = module.__dict__.get("main")
        if not isinstance(entry, _WorkerMainFn):
            raise RuntimeError("report_to_wechat.app.worker_cli.main is not callable")
        return int(entry(worker_args))
    finally:
        if log_handle is not None:
            log_handle.flush()
            log_handle.close()


def _add_server_flags(parser: ConsoleArgumentParser) -> None:
    ui = parser.add_mutually_exclusive_group()
    ui.add_argument(
        "--no-browser",
        action="store_true",
        help="start the server without opening any window or browser",
    )
    ui.add_argument(
        "--browser",
        action="store_true",
        help="open the default browser instead of the desktop shell",
    )
    parser.add_argument(
        "--shell-mode",
        action="store_true",
        help="run supervised by the desktop shell (disable 90s idle exit; stop on stdin EOF)",
    )
    parser.add_argument("--remote-debugging-port", type=int, help=argparse.SUPPRESS)
    parser.add_argument(
        "--port", type=int, default=0, help="local port (default: random)"
    )
    parser.add_argument("--ready-file", type=Path, help=argparse.SUPPRESS)
    parser.add_argument(
        "--no-update-check",
        action="store_true",
        help="skip the automatic GitHub release check at startup",
    )
    parser.add_argument(
        "sources",
        nargs="*",
        type=Path,
        help="Word, PDF or PPT reports (.doc/.docx/.pdf/.ppt/.pptx) to convert right away in auto mode",
    )


def build_arg_parser(
    prog_name: str,
    *,
    on_error_attach: Callable[[], object] | None = None,
) -> ConsoleArgumentParser:
    """Build the frozen V4.0 CLI parser."""
    from report_to_wechat.app.maintenance import ConsoleArgumentParser

    parser = ConsoleArgumentParser(
        prog=prog_name,
        description=(
            f"Word/PPT-to-WeChat report workbench {APP_VERSION}. Converts "
            "Soochow-template Word, PDF or PPT reports into HTML for the WeChat "
            "Official Account editor."
        ),
        epilog=(
            f"Maintenance: {prog_name} --export-maintenance <empty dir> writes "
            "this version's source code and maintenance docs; start with MAINTAINING.md."
        ),
        on_error_attach=on_error_attach,
    )
    parser.add_argument(
        "-V", "--version", action="version", version=f"WordToWeChat {APP_VERSION}"
    )
    parser.add_argument(
        "--export-maintenance",
        type=Path,
        metavar="DIR",
        help="export source code, MAINTAINING.md and the WeChat layout checklist to DIR, then exit",
    )
    parser.add_argument(
        "--engine-root",
        type=Path,
        help="directory holding configs/ and assets/ (default: built-in)",
    )
    _add_server_flags(parser)
    return parser


def write_ready_file_atomic(ready_file: Path, payload: ReadyPayload) -> None:
    """Atomically write `--ready-file` JSON (`0o600` temp file + replace) without logging."""
    ready_file.parent.mkdir(parents=True, exist_ok=True)
    temp = ready_file.with_name(
        f".{ready_file.name}.{os.getpid()}.{secrets.token_hex(6)}.tmp"
    )
    flags = os.O_CREAT | os.O_EXCL | os.O_WRONLY
    fd = os.open(str(temp), flags, 0o600)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(json.dumps(payload.to_dict(), ensure_ascii=False))
        os.replace(temp, ready_file)
    except Exception:
        temp.unlink(missing_ok=True)
        raise


def start_stdin_eof_watcher(
    stdin_stream: BinaryIO, on_eof: Callable[[], None]
) -> threading.Thread:
    """Monitor piped stdin in `--shell-mode` and invoke `on_eof()` when the parent exits."""

    def watch() -> None:
        try:
            while stdin_stream.read(1):
                continue
        except (OSError, ValueError):
            pass_eof = True
            _ = pass_eof
        on_eof()

    thread = threading.Thread(target=watch, daemon=True)
    thread.start()
    return thread


def _probe_drop_candidates(sources: Sequence[Path]) -> list[DropCandidate]:
    from report_to_wechat.domain.job_policy import DropCandidate

    candidates: list[DropCandidate] = []
    for raw in sources:
        resolved = raw.expanduser()
        if not resolved.is_absolute():
            resolved = resolved.resolve()
        try:
            exists = resolved.is_file()
            size = resolved.stat().st_size if exists else None
        except OSError:
            exists, size = False, None
        candidates.append(
            DropCandidate(
                raw_path=str(resolved), exists_as_file=exists, size_bytes=size
            )
        )
    return candidates


def _show_alert_async(host: PlatformHost, title: str, message: str) -> None:
    threading.Thread(target=host.show_alert, args=(title, message), daemon=True).start()


def _queue_startup_sources(
    workbench: Workbench,
    host: PlatformHost,
    sources: Sequence[Path],
    port: int,
) -> str:
    from report_to_wechat.domain.job_policy import (
        AUTO_MODE,
        AUTO_TYPE,
        filter_dropped_paths,
    )

    base_url = f"http://127.0.0.1:{port}/?token={workbench.token}"
    if not sources:
        return base_url
    caps = workbench.effective_capabilities()
    filtered = filter_dropped_paths(_probe_drop_candidates(sources), capabilities=caps)
    if filtered.notice:
        _show_alert_async(host, "报告转公众号", filtered.notice)
    if not filtered.accepted:
        return base_url
    settings = workbench.load_settings()
    settings_payload = settings.to_dict()
    if not caps.word_installed:
        settings_payload["forecast_tables"] = False
    try:
        job_id = workbench.create_job(
            {
                "inputs": [{"path": p} for p in filtered.accepted],
                "modes": [AUTO_MODE],
                "toc": True,
                "report_type": AUTO_TYPE,
                "title_type": AUTO_TYPE,
                **settings_payload,
            },
            persist_settings=False,
        )
        return f"http://127.0.0.1:{port}/job/{job_id}?token={workbench.token}"
    except ValueError as exc:
        _show_alert_async(host, "报告转公众号", f"未能自动开始转换：{exc}")
        return base_url


def _build_server_runtime(
    args: argparse.Namespace,
    container: AppContainer,
) -> tuple[Workbench, UpdaterService, WorkbenchHTTPServer, int]:
    from report_to_wechat.app.composition import create_workbench_services
    from report_to_wechat.app.http_server import WorkbenchHTTPServer
    from report_to_wechat.app.workbench import resolve_engine_root

    engine_root = resolve_engine_root(args.engine_root)
    workbench, updater = create_workbench_services(
        container, engine_root=engine_root, shell_mode=args.shell_mode
    )
    workbench.eta_store.remove_legacy_file()
    workbench.start_orphan_cleanup_async()
    workbench.start_dependency_warmup_async()
    server = WorkbenchHTTPServer(("127.0.0.1", args.port), workbench, updater=updater)
    return workbench, updater, server, int(server.server_port)


def _publish_ready_state(
    args: argparse.Namespace,
    workbench: Workbench,
    port: int,
    ready_url: str,
) -> bool:
    from report_to_wechat.app.ports import ReadyPayload

    published = False
    if args.ready_file is not None:
        ready = ReadyPayload(
            url=ready_url,
            port=port,
            token=workbench.token,
            pid=os.getpid(),
            version=APP_VERSION,
        )
        write_ready_file_atomic(args.ready_file, ready)
        published = True
    elif (
        not args.shell_mode
        and sys.stdout is not None
        and getattr(sys.stdout, "isatty", lambda: False)()
    ):
        print(ready_url, flush=True)
    return published


def _start_background_services(
    args: argparse.Namespace,
    workbench: Workbench,
    updater: UpdaterService,
    server: WorkbenchHTTPServer,
    *,
    stdin_stream: BinaryIO | None,
) -> None:
    startup_ready = threading.Event()
    startup_ready.set()
    if not args.no_update_check:
        updater.maybe_schedule_background_check(startup_ready=startup_ready)
    workbench.start_maintenance_loop(server.shutdown)
    if args.shell_mode:
        stream = sys.stdin.buffer if stdin_stream is None else stdin_stream

        def on_eof() -> None:
            workbench.cancel_all_for_shutdown()
            server.shutdown()

        start_stdin_eof_watcher(stream, on_eof)


def _run_workbench_server(
    args: argparse.Namespace,
    container: AppContainer,
    *,
    stdin_stream: BinaryIO | None = None,
) -> int:
    if args.ready_file is not None and args.sources:
        _reject_path_collision(args.ready_file, args.sources, "--ready-file")
    host = container.adapters.platform_host
    if host is None:
        raise RuntimeError("AppContainer has no wired PlatformHost.")
    workbench, updater, server, port = _build_server_runtime(args, container)
    workbench.last_activity = time.monotonic()
    server_thread = threading.Thread(
        target=server.serve_forever, kwargs={"poll_interval": 0.5}, daemon=True
    )
    published_ready = False
    try:
        server_thread.start()
        _start_background_services(
            args, workbench, updater, server, stdin_stream=stdin_stream
        )
        open_url = _queue_startup_sources(workbench, host, args.sources, port)
        published_ready = _publish_ready_state(args, workbench, port, open_url)
        from report_to_wechat.app.composition import create_desktop_window

        window = create_desktop_window(
            shell_mode=args.shell_mode, no_browser=args.no_browser
        )
        if window is not None and not window.is_shell_managed():
            try:
                window.open_url(open_url)
            except RuntimeError as exc:
                workbench.window_failure = str(exc)
                raise
        while server_thread.is_alive():
            server_thread.join(timeout=0.5)
    except KeyboardInterrupt:
        workbench.cancel_all_for_shutdown()
    finally:
        ready_to_clean = args.ready_file if published_ready else None
        _teardown_server(server, server_thread, workbench, updater, ready_to_clean)
    return 0


def _teardown_server(
    server: WorkbenchHTTPServer,
    server_thread: threading.Thread,
    workbench: Workbench,
    updater: UpdaterService,
    ready_file: Path | None,
) -> None:
    if server_thread.is_alive():
        server.shutdown()
        server_thread.join(timeout=3.0)
    server.server_close()
    workbench.shutdown()
    updater.wait_idle(timeout_s=2.0)
    if ready_file is not None:
        ready_file.unlink(missing_ok=True)


def run_cli(
    argv: Sequence[str] | None = None,
    *,
    platform_kind: PlatformKind | None = None,
    stdin_stream: BinaryIO | None = None,
) -> int:
    """Main CLI entry point returning a process exit code."""
    raw_argv = list(sys.argv if argv is None else argv)
    worker_exit = dispatch_worker_if_requested(raw_argv)
    if worker_exit is not None:
        return worker_exit
    from report_to_wechat.app.composition import build_container, detect_platform_kind
    from report_to_wechat.app.maintenance import (
        export_maintenance,
        resolve_bundle_root,
        wants_console,
    )
    from report_to_wechat.app.workbench import resolve_engine_root

    resolved_platform = (
        detect_platform_kind() if platform_kind is None else platform_kind
    )
    attach_fn = console_attacher(resolved_platform)
    if wants_console(raw_argv) and attach_fn is not None:
        attach_fn()
    normalized = [raw_argv[0], *("--help" if a == "/?" else a for a in raw_argv[1:])]
    parser = build_arg_parser(Path(normalized[0]).name, on_error_attach=attach_fn)
    args = parser.parse_args(normalized[1:])
    if args.export_maintenance is not None:
        engine_root = resolve_engine_root(args.engine_root)
        written = export_maintenance(
            args.export_maintenance, bundle_root=resolve_bundle_root(engine_root)
        )
        print(
            f"Exported {len(written)} files to {args.export_maintenance.resolve()}; "
            "start with MAINTAINING.md."
        )
        return 0
    container = build_container(
        platform_kind=resolved_platform, shell_mode=args.shell_mode
    )
    return _run_workbench_server(args, container, stdin_stream=stdin_stream)


def main(argv: Sequence[str] | None = None) -> int:
    """Top-level console/GUI entry with alert fallback on unexpected startup failure."""
    try:
        return run_cli(argv)
    except SystemExit as exc:
        if isinstance(exc.code, int):
            return exc.code
        if exc.code is not None and sys.stderr is not None:
            sys.stderr.write(f"{exc.code}\n")
        return 1
    except (OSError, RuntimeError, ValueError, ImportError):
        message = traceback.format_exc()
        if sys.stderr is not None:
            sys.stderr.write(message)
        try:
            from report_to_wechat.app.composition import (
                create_platform_host,
                detect_platform_kind,
            )

            host, _ = create_platform_host(detect_platform_kind())
            host.show_alert("报告转公众号：启动失败", message)
        except OSError:
            return 1
        return 1


if __name__ == "__main__":
    sys.exit(main())
