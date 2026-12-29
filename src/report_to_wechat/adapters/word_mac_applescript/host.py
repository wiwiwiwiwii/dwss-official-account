"""macOS Microsoft Word AppleScript implementation of `WordDocumentHost`."""

from __future__ import annotations

import contextlib
import os
import re
import secrets
import shutil
from collections.abc import Iterator, Sequence
from dataclasses import dataclass, replace
from pathlib import Path
from types import TracebackType

from report_to_wechat.adapters.word_mac_applescript.exported_html import (
    copy_html_and_companions,
    warn_skipped_labels,
)
from report_to_wechat.adapters.word_mac_applescript.lifecycle import (
    DEFAULT_WORD_CONTAINER_TMP,
    DEFAULT_WORD_LOCK_FILE,
    MacWordDeps,
    OwnerRecord,
    WordProbeStatus,
    WordProcessIdentity,
    ensure_not_encrypted,
    recover_word_orphans_strict,
    validate_docx_probe,
    word_process_lock,
    write_owner_record,
)
from report_to_wechat.adapters.word_mac_applescript.scripts import (
    CLEANUP_TIMEOUT_S,
    EXPORT_HTML_SCRIPT,
    EXPORT_TIMEOUT_S,
    LOCATE_BLOCKS_SCRIPT,
    LOCATE_TIMEOUT_S,
    PREFLIGHT_TIMEOUT_S,
    PROBE_SCRIPT,
    PROBE_TIMEOUT_S,
    QUIT_IF_EMPTY_SCRIPT,
    READ_STATE_SCRIPT,
    WORK_PREFIX,
    WordOsascriptError,
    describe_word_error,
    normalize_alerts,
    normalize_security,
    strip_clean_close_marker,
)
from report_to_wechat.app.ports import (
    CommentVerificationError,
    ConversionError,
    FailedBlockLocator,
    LogCallback,
    WordHtmlExportResult,
    WordProbeResult,
)


def _noop_log(_message: str) -> None:
    return None


@dataclass(frozen=True, slots=True)
class _AtomicContext:
    token: str
    workdir: Path
    sandbox_src: Path
    started: bool
    word_identity: WordProcessIdentity | None
    saved_security: str
    saved_alerts: str


@dataclass(frozen=True, slots=True)
class MacWordConfig:
    """Optional configuration overrides for `MacAppleScriptWordHost`."""

    live_toc_pages: bool = True
    container_tmp: Path | None = None
    lock_file: Path | None = None
    deps: MacWordDeps | None = None


def _parse_toc_pairs(raw: str) -> dict[str, int]:
    pages: dict[str, int] = {}
    for pair in raw.split(","):
        name, sep, page_str = pair.partition("=")
        if not sep or not name.strip():
            continue
        with contextlib.suppress(ValueError):
            page = int(page_str.strip())
            if page > 0:
                pages[name.strip()] = page
    return pages


def _parse_probe_reply(reply: str) -> tuple[int | None, bool, dict[str, int]]:
    page1_count: int | None = None
    bm_created = False
    toc_pages: dict[str, int] = {}
    for segment in reply.split("|"):
        if segment.startswith("P1="):
            with contextlib.suppress(ValueError):
                val = int(segment[3:].strip())
                if val > 0:
                    page1_count = val
        elif segment == "BM=1":
            bm_created = True
        elif segment.startswith("TOC="):
            toc_pages = _parse_toc_pairs(segment[4:])
    return page1_count, bm_created, toc_pages


def _parse_locate_reply(reply: str) -> dict[int, list[int]]:
    found: dict[int, list[int]] = {}
    for line in reply.splitlines():
        idx_str, sep, pages_str = line.partition("=")
        if not sep:
            continue
        with contextlib.suppress(ValueError):
            idx = int(idx_str.strip())
            pages = [
                val
                for p in pages_str.split(",")
                if (s := p.strip()).isdigit() and (val := int(s)) > 0
            ]
            if pages:
                found[idx] = pages
    return found


def _build_needles_payload(locators: Sequence[FailedBlockLocator]) -> str:
    rows: list[str] = []
    for item in locators:
        pieces = re.split(r"\s+", item.opening.replace("^", " "))
        needle = (
            max(pieces, key=len, default="")[:20].replace("\t", " ").replace("\n", " ")
        )
        if len(needle) >= 4:
            rows.append(f"{item.idx}\t{needle}")
    return "\n".join(rows)


def _join_bookmarks(toc_bookmarks: Sequence[str], *, enabled: bool) -> str:
    if not enabled or not toc_bookmarks:
        return ""
    ordered: list[str] = []
    for name in toc_bookmarks:
        cleaned = name.strip().replace("|", "")
        if cleaned and cleaned not in ordered:
            ordered.append(cleaned)
    return "|".join(ordered)


class MacAppleScriptWordHost:
    """`WordDocumentHost` backed by macOS Microsoft Word AppleScript.

    Every operation acquires `flock`, recovers dead/abandoned orphans BEFORE reading
    Word's current settings, opens a private sandbox copy verified by exact canonical
    POSIX path, restores settings with verification, and quits Word only after a fresh
    PID+lstart match confirms it is the instance this operation started.
    """

    def __init__(
        self,
        *,
        image_ppi: int = 220,
        marker_token: str = "",
        on_log: LogCallback = _noop_log,
        config: MacWordConfig | None = None,
    ) -> None:
        cfg = MacWordConfig() if config is None else config
        self._image_ppi = image_ppi
        self._marker_token = marker_token
        self._on_log = on_log
        self._live_toc_pages = cfg.live_toc_pages
        self._container_tmp = cfg.container_tmp or DEFAULT_WORD_CONTAINER_TMP
        self._lock_file = cfg.lock_file or DEFAULT_WORD_LOCK_FILE
        self._deps = MacWordDeps() if cfg.deps is None else cfg.deps
        self._in_context = False
        self._session_started_identity: WordProcessIdentity | None = None
        self._session_abandoned = False
        self._session_owner_dir: Path | None = None
        self._session_owner_record: OwnerRecord | None = None

    def __enter__(self) -> MacAppleScriptWordHost:
        if self._deps.osascript_finder() is None:
            raise ConversionError("当前环境缺少 osascript，无法调用 Microsoft Word。")
        if self._deps.word_finder() is None:
            raise ConversionError(
                "未检测到 Microsoft Word 桌面版（Microsoft Word.app）。"
            )
        self._in_context = True
        self._session_started_identity = None
        self._session_abandoned = False
        self._session_owner_dir = None
        self._session_owner_record = None
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        tb: TracebackType | None,
    ) -> None:
        _ = (exc_type, exc, tb)
        started_ident = self._session_started_identity
        abandoned = self._session_abandoned
        session_dir = self._session_owner_dir
        session_rec = self._session_owner_record
        self._in_context = False
        self._session_started_identity = None
        self._session_abandoned = False
        self._session_owner_dir = None
        self._session_owner_record = None
        if started_ident is None or abandoned:
            return
        self._finalize_session_word(started_ident, session_dir, session_rec)

    def _finalize_session_word(
        self,
        started_ident: WordProcessIdentity,
        session_dir: Path | None,
        session_rec: OwnerRecord | None,
    ) -> None:
        confirmed = False
        try:
            with word_process_lock(self._lock_file):
                confirmed = self._maybe_quit_word(
                    started=True, recorded_identity=started_ident
                )
        except Exception as quit_exc:  # noqa: BLE001 - exit quit is fail-soft
            self._on_log(f"[warn] 退出空 Microsoft Word 进程失败：{quit_exc}")
        if session_dir is None:
            return
        if confirmed:
            with contextlib.suppress(OSError):
                shutil.rmtree(session_dir)
        else:
            self._mark_abandoned(session_dir, session_rec)

    def _stage_atomic_workdir(
        self, src: Path, out_name: str | None = None
    ) -> tuple[str, Path, Path, tuple[str, ...]]:
        self._container_tmp.mkdir(parents=True, exist_ok=True)
        token = f"{WORK_PREFIX}{secrets.token_hex(6)}"
        workdir = self._container_tmp / token
        workdir.mkdir(parents=True, exist_ok=True)
        resolved_dir = workdir.resolve()
        sandbox_src = resolved_dir / f"src{src.suffix.lower()}"
        shutil.copyfile(src, sandbox_src)
        with contextlib.suppress(OSError):
            os.chmod(sandbox_src, 0o600)
        tracked = (
            (str(sandbox_src), str(resolved_dir / out_name))
            if out_name
            else (str(sandbox_src),)
        )
        return token, resolved_dir, sandbox_src, tracked

    def _read_word_state(self) -> tuple[bool, str, str]:
        try:
            reply = self._deps.runner(READ_STATE_SCRIPT, (), PREFLIGHT_TIMEOUT_S)
        except WordOsascriptError as exc:
            raise describe_word_error("start", str(exc)) from exc
        parts = reply.split("|")
        started = len(parts) >= 1 and parts[0].strip() == "1"
        saved_sec = normalize_security(parts[1] if len(parts) >= 2 else "unknown")
        saved_alerts = normalize_alerts(parts[2] if len(parts) >= 3 else "unknown")
        if saved_sec == "unknown" or saved_alerts == "unknown":
            raise ConversionError(
                "无法读取 Microsoft Word 当前的宏安全或弹窗设置，为避免破坏原有设置已中止操作。"
            )
        return started, saved_sec, saved_alerts

    def _maybe_quit_word(
        self, *, started: bool, recorded_identity: WordProcessIdentity | None
    ) -> bool:
        if not started or recorded_identity is None:
            return True
        fresh = self._deps.word_identity_probe()
        if fresh.status is WordProbeStatus.UNAVAILABLE:
            return False
        if (
            fresh.status is WordProbeStatus.NOT_RUNNING
            or fresh.identity != recorded_identity
        ):
            return True
        try:
            self._deps.runner(QUIT_IF_EMPTY_SCRIPT, (), CLEANUP_TIMEOUT_S)
        except (WordOsascriptError, OSError, RuntimeError) as exc:
            self._on_log(f"[warn] 退出空 Microsoft Word 进程失败：{exc}")
            return False
        return True

    def _mark_abandoned(self, workdir: Path, record: OwnerRecord | None) -> None:
        if record is not None:
            with contextlib.suppress(OSError):
                write_owner_record(workdir, replace(record, abandoned=True))

    def _clear_session_owner_dir(self) -> None:
        old_dir = self._session_owner_dir
        self._session_owner_dir = None
        self._session_owner_record = None
        if old_dir is not None:
            with contextlib.suppress(OSError):
                shutil.rmtree(old_dir)

    def _persist_session_owner(
        self, ident: WordProcessIdentity, saved_sec: str, saved_alerts: str
    ) -> None:
        rec = self._session_owner_record
        if (
            self._session_owner_dir is not None
            and rec is not None
            and rec.word_pid == ident.pid
            and rec.word_lstart == ident.lstart
            and (self._session_owner_dir / "owner.json").is_file()
        ):
            return
        self._clear_session_owner_dir()
        token = f"{WORK_PREFIX}session-{secrets.token_hex(6)}"
        session_dir = self._container_tmp / token
        session_dir.mkdir(parents=True, exist_ok=True)
        resolved = session_dir.resolve()
        session_record = OwnerRecord(
            pid=os.getpid(),
            word_pid=ident.pid,
            word_lstart=ident.lstart,
            started=True,
            token=token,
            paths=(),
            saved_security=saved_sec,
            saved_alerts=saved_alerts,
            abandoned=False,
        )
        try:
            write_owner_record(resolved, session_record)
        except OSError as exc:
            with contextlib.suppress(OSError):
                shutil.rmtree(resolved)
            raise ConversionError(
                f"无法持久化 Microsoft Word 会话恢复记录：{exc}"
            ) from exc
        self._session_owner_dir = resolved
        self._session_owner_record = session_record

    def _sync_context_session(
        self,
        *,
        owned_started: bool,
        ident: WordProcessIdentity | None,
        saved_sec: str,
        saved_alerts: str,
    ) -> None:
        if not self._in_context:
            return
        if owned_started and ident is not None:
            self._session_started_identity = ident
            self._session_abandoned = False
            self._persist_session_owner(ident, saved_sec, saved_alerts)
        elif self._session_abandoned:
            self._session_started_identity = None
            self._session_abandoned = False
            self._clear_session_owner_dir()

    def _begin_owner_session(
        self, token: str, workdir: Path, sandbox_src: Path, tracked: tuple[str, ...]
    ) -> tuple[_AtomicContext, OwnerRecord]:
        started, saved_sec, saved_alerts = self._read_word_state()
        probe = self._deps.word_identity_probe()
        ident = probe.identity if probe.status is WordProbeStatus.RUNNING else None
        owned_started = started or (
            self._session_started_identity is not None
            and ident == self._session_started_identity
        )
        record = OwnerRecord(
            pid=os.getpid(),
            word_pid=None if ident is None else ident.pid,
            word_lstart="" if ident is None else ident.lstart,
            started=owned_started,
            token=token,
            paths=tracked,
            saved_security=saved_sec,
            saved_alerts=saved_alerts,
            abandoned=False,
        )
        try:
            write_owner_record(workdir, record)
        except OSError as exc:
            raise ConversionError(
                f"无法持久化 Microsoft Word 会话恢复记录：{exc}"
            ) from exc
        self._sync_context_session(
            owned_started=owned_started,
            ident=ident,
            saved_sec=saved_sec,
            saved_alerts=saved_alerts,
        )
        ctx = _AtomicContext(
            token, workdir, sandbox_src, owned_started, ident, saved_sec, saved_alerts
        )
        return ctx, record

    def _recovery_deps(self) -> MacWordDeps:
        if self._session_owner_dir is None:
            return self._deps
        my_pid = os.getpid()
        base_alive = self._deps.pid_alive
        return replace(
            self._deps, pid_alive=lambda pid: pid == my_pid or base_alive(pid)
        )

    @contextlib.contextmanager
    def _atomic_session(
        self, src: Path, *, out_name: str | None = None
    ) -> Iterator[_AtomicContext]:
        ensure_not_encrypted(src)
        with word_process_lock(self._lock_file):
            recover_word_orphans_strict(
                self._container_tmp, self._recovery_deps(), self._on_log
            )
            token, workdir, sandbox_src, tracked = self._stage_atomic_workdir(
                src, out_name
            )
            keep_for_recovery = False
            ctx: _AtomicContext | None = None
            record: OwnerRecord | None = None
            try:
                ctx, record = self._begin_owner_session(
                    token, workdir, sandbox_src, tracked
                )
                yield ctx
            except WordOsascriptError as exc:
                _, closed_cleanly = strip_clean_close_marker(str(exc))
                if not closed_cleanly:
                    keep_for_recovery = True
                    self._mark_abandoned(workdir, record)
                    if self._in_context:
                        self._session_abandoned = True
                        self._clear_session_owner_dir()
                raise
            finally:
                if not keep_for_recovery:
                    if ctx is not None and not self._in_context:
                        self._maybe_quit_word(
                            started=ctx.started, recorded_identity=ctx.word_identity
                        )
                    with contextlib.suppress(OSError):
                        shutil.rmtree(workdir)

    def create_docx_probe(
        self, src: Path, dst: Path, *, toc_bookmarks: Sequence[str] = ()
    ) -> WordProbeResult:
        """Export `src` as a validated `.docx` probe with `_r2wx_page1` and optional TOC pages."""
        toc_arg = _join_bookmarks(toc_bookmarks, enabled=self._live_toc_pages)
        try:
            with self._atomic_session(src, out_name="probe.docx") as ctx:
                sandbox_dst = ctx.workdir / "probe.docx"
                args = [
                    str(ctx.sandbox_src),
                    str(sandbox_dst),
                    ctx.saved_security,
                    ctx.saved_alerts,
                    toc_arg,
                ]
                reply = self._deps.runner(PROBE_SCRIPT, args, PROBE_TIMEOUT_S)
                page1_count, bm_created, toc_pages = _parse_probe_reply(reply)
                validate_docx_probe(sandbox_dst, require_page1_bookmark=bm_created)
                dst.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(sandbox_dst, dst)
        except WordOsascriptError as exc:
            raise describe_word_error("生成 .docx 探测文件", str(exc)) from exc
        return WordProbeResult(
            docx_path=dst, page1_para_count=page1_count, toc_pages=toc_pages
        )

    def _export_html_once(
        self, src: Path, dst: Path, image_ppi: int, toc_arg: str
    ) -> WordHtmlExportResult:
        out_name = (
            dst.name if dst.suffix.lower() in (".htm", ".html") else f"{dst.stem}.html"
        )
        try:
            with self._atomic_session(src, out_name=out_name) as ctx:
                sandbox_dst = ctx.workdir / out_name
                args = [
                    str(ctx.sandbox_src),
                    str(sandbox_dst),
                    str(image_ppi),
                    ctx.saved_security,
                    ctx.saved_alerts,
                    toc_arg,
                ]
                reply = self._deps.runner(EXPORT_HTML_SCRIPT, args, EXPORT_TIMEOUT_S)
                heights = copy_html_and_companions(sandbox_dst, dst)
                warn_skipped_labels(src, heights, self._on_log)
        except WordOsascriptError as exc:
            raise describe_word_error("导出筛选网页", str(exc)) from exc
        toc_pages = _parse_toc_pairs(reply[4:]) if reply.startswith("TOC=") else {}
        return WordHtmlExportResult(html_path=dst, toc_pages=toc_pages)

    def export_html(
        self,
        src: Path,
        dst: Path,
        *,
        image_ppi: int,
        toc_bookmarks: Sequence[str] = (),
        relinked: Path | None = None,
    ) -> WordHtmlExportResult:
        """Export `src` (or `relinked` copy) to filtered HTML and resolve `toc_bookmarks`."""
        ppi = image_ppi or self._image_ppi
        toc_arg = _join_bookmarks(toc_bookmarks, enabled=self._live_toc_pages)
        if relinked is None:
            return self._export_html_once(src, dst, ppi, toc_arg)
        try:
            return self._export_html_once(relinked, dst, ppi, toc_arg)
        except CommentVerificationError:
            raise
        except ConversionError as exc:
            self._on_log(
                f"  [relink] export failed, re-exporting original: {type(exc).__name__}: {exc}"
            )
            return self._export_html_once(src, dst, ppi, toc_arg)

    def locate_failed_blocks(
        self, src: Path, locators: Sequence[FailedBlockLocator]
    ) -> dict[int, list[int]]:
        """Locate Word physical page numbers for failed blocks; fail-soft on all errors."""
        payload = _build_needles_payload(locators)
        if not payload:
            return {}
        try:
            with self._atomic_session(src) as ctx:
                args = [
                    str(ctx.sandbox_src),
                    ctx.saved_security,
                    ctx.saved_alerts,
                    payload,
                ]
                reply = self._deps.runner(LOCATE_BLOCKS_SCRIPT, args, LOCATE_TIMEOUT_S)
                return _parse_locate_reply(reply)
        except Exception as exc:  # noqa: BLE001 - Opus Decision 3: locate_failed_blocks degrades to {}
            self._on_log(f"  [warn] could not locate Word page numbers: {exc}")
            return {}
